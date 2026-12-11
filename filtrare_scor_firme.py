"""
Filters companies from a multi-year Excel file (sheets "2025" ... "2016") and
adds a hiring-likelihood score (0-100).

Steps:
  1. Makes a copy of the original workbook (the original is never modified).
  2. Reads every year sheet, matching companies across years by CUI.
  3. Keeps only companies that, in the reference year (2025):
       - have financial data,
       - have "Numar mediu de salariati" > 4,
       - have "Cifra de afaceri neta" > 10,000,000.
  4. Computes a score from the company's multi-year history (employee growth,
     turnover growth, profitability, productivity, financial health) and writes
     the result into a new sheet of the copy, sorted by score.

Requirements:  pip install pandas openpyxl
"""

import re
import shutil
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# =============================== CONFIG ===================================
INPUT_PATH = r"C:\Users\Dan\Downloads\Firme research\04.11.2026\firme_timis_filtrat_caen_financial_data_executed_input.xlsx"   # <-- path of the original Excel file
OUTPUT_PATH = None          # None -> "<original name>_filtrat.xlsx" next to the original
NEW_SHEET_NAME = "Filtrate_Scor"
INFO_SHEET_NAME = "Scor_Explicatie"
REFERENCE_YEAR = 2025       # the year in which the company must have financial data
FIRST_YEAR = 2016           # sheets of earlier years are ignored (no financial data)
MIN_EMPLOYEES = 4           # strictly greater than
MIN_TURNOVER = 10_000_000   # strictly greater than
INCLUDE_DETAIL_COLUMNS = True   # also write the indicators behind the score

# Weights of the score components (must add up to 1.0)
WEIGHTS = {
    "emp_cagr":        0.15,  # average yearly employee growth over all available years
    "emp_recent":      0.12,  # employee growth last year -> reference year
    "emp_consistency": 0.08,  # share of years in which the headcount went up
    "to_cagr":         0.12,  # average yearly turnover growth
    "to_recent":       0.08,  # turnover growth last year -> reference year
    "margin_ref":      0.15,  # net profit margin in the reference year
    "margin_avg":      0.05,  # average net margin over the last 3 available years
    "prod_cagr":       0.05,  # growth of turnover per employee (workload pressure)
    "debt_ratio":      0.08,  # debts / total assets (lower is better)
    "cash_to_debt":    0.07,  # cash / debts (higher is better)
    "history":         0.05,  # how many years of data exist (reliability)
}
# ==========================================================================

COL_NAME = "DENUMIRE"
COL_CUI = "CUI"
COL_TURNOVER = "Cifra de afaceri neta"
COL_EMP = "Numar mediu de salariati"
COL_NET_PROFIT = "Profitul sau pierderea net(a) a exercitiului financiar -Profit"
COL_NET_LOSS = "Profitul sau pierderea net(a) a exercitiului financiar -Pierdere"
COL_DEBT = "DATORII"
COL_CURRENT_ASSETS = "ACTIVE CIRCULANTE - TOTAL, din care"
COL_FIXED_ASSETS = "ACTIVE IMOBILIZATE - TOTAL"
COL_CASH = "Casa si conturi la banci"

# All numeric financial columns. A company "has financial data" in a year if
# at least one of them is filled in.
FINANCIAL_COLS = [
    COL_CURRENT_ASSETS,
    "Stocuri (materii prime, materiale, productie in curs de executie, "
    "semifabricate, produse finite, marfuri etc.)",
    "Creante",
    COL_CASH,
    "CHELTUIELI IN AVANS",
    COL_DEBT,
    "CAPITALURI - TOTAL, din care:",
    "Capital subscris varsat",
    COL_TURNOVER,
    "VENITURI TOTALE",
    "CHELTUIELI TOTALE",
    "Profitul sau pierderea brut(a) -Profit",
    "Profitul sau pierderea brut(a) -Pierdere",
    COL_NET_PROFIT,
    COL_NET_LOSS,
    COL_EMP,
    COL_FIXED_ASSETS,
]


def norm(name) -> str:
    """Normalise a header so small spacing/case differences don't matter."""
    return re.sub(r"\s+", " ", str(name)).strip().lower()


WANTED = [COL_NAME, COL_CUI] + FINANCIAL_COLS
WANTED_BY_NORM = {norm(c): c for c in WANTED}


def clean_cui(value):
    if pd.isna(value):
        return None
    s = str(value).strip().upper()
    s = re.sub(r"^RO", "", s).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s or None


def to_number(series: pd.Series) -> pd.Series:
    if series.dtype == object:
        series = series.astype(str).str.replace(r"\s", "", regex=True)
    return pd.to_numeric(series, errors="coerce")


def load_year(xls: pd.ExcelFile, sheet: str) -> pd.DataFrame:
    df = pd.read_excel(
        xls, sheet_name=sheet, dtype=object,
        usecols=lambda c: norm(c) in WANTED_BY_NORM,
    )
    df = df.rename(columns=lambda c: WANTED_BY_NORM[norm(c)])
    # A sheet can contain the same column twice (e.g. "CUI" and "CUI ");
    # merge them into one, taking the first non-empty value in each row.
    if df.columns.duplicated().any():
        dupes = sorted(set(df.columns[df.columns.duplicated()]))
        print(f"  ! sheet {sheet}: duplicate columns merged: {dupes}")
        df = pd.DataFrame({
            col: df.loc[:, df.columns == col].bfill(axis=1).iloc[:, 0]
            for col in df.columns.unique()
        })
    for col in WANTED:
        if col not in df.columns:
            print(f"  ! sheet {sheet}: column '{col}' not found, treated as empty")
            df[col] = np.nan

    df[COL_CUI] = df[COL_CUI].map(clean_cui)
    df = df.dropna(subset=[COL_CUI])
    for col in FINANCIAL_COLS:
        df[col] = to_number(df[col])

    df["HAS_DATA"] = df[FINANCIAL_COLS].notna().any(axis=1)
    # If a CUI appears twice in the same sheet, keep the row with data
    df = df.sort_values("HAS_DATA", ascending=False).drop_duplicates(COL_CUI)
    df["YEAR"] = int(sheet.strip())
    return df


# ------------------------------ indicators --------------------------------
def growth_stats(years: np.ndarray, values: np.ndarray, ref_year: int) -> dict:
    """CAGR, last-year growth and consistency of a positive series."""
    out = {"cagr": np.nan, "recent": np.nan, "consistency": np.nan}
    mask = ~np.isnan(values) & (values > 0)
    y, v = years[mask], values[mask]
    if len(y) < 2 or y[-1] != ref_year:
        return out
    span = y[-1] - y[0]
    out["cagr"] = (v[-1] / v[0]) ** (1 / span) - 1
    if y[-2] == ref_year - 1:
        out["recent"] = v[-1] / v[-2] - 1
    diffs = np.diff(v)
    out["consistency"] = np.mean(np.where(diffs > 0, 1.0, np.where(diffs == 0, 0.5, 0.0)))
    return out


def company_metrics(g: pd.DataFrame, ref_year: int) -> dict:
    g = g.sort_values("YEAR")
    years = g["YEAR"].to_numpy()
    emp = g[COL_EMP].to_numpy(dtype=float)
    turnover = g[COL_TURNOVER].to_numpy(dtype=float)

    emp_s = growth_stats(years, emp, ref_year)
    to_s = growth_stats(years, turnover, ref_year)

    with np.errstate(divide="ignore", invalid="ignore"):
        productivity = np.where((emp > 0) & (turnover > 0), turnover / emp, np.nan)
    prod_s = growth_stats(years, productivity, ref_year)

    net = g[COL_NET_PROFIT].fillna(0).to_numpy() - g[COL_NET_LOSS].fillna(0).to_numpy()
    with np.errstate(divide="ignore", invalid="ignore"):
        margin = np.where(turnover > 0, net / turnover, np.nan)
    ref_idx = np.where(years == ref_year)[0][0]
    recent_mask = years >= ref_year - 2
    margin_avg = np.nanmean(margin[recent_mask]) if np.any(~np.isnan(margin[recent_mask])) else np.nan

    ref = g.iloc[ref_idx]
    assets = np.nansum([ref[COL_CURRENT_ASSETS], ref[COL_FIXED_ASSETS]])
    debt = ref[COL_DEBT]
    cash = ref[COL_CASH]
    debt_ratio = debt / assets if assets > 0 and pd.notna(debt) else np.nan
    if pd.notna(debt) and debt > 0 and pd.notna(cash):
        cash_to_debt = min(cash / debt, 2.0)
    elif (pd.isna(debt) or debt == 0) and pd.notna(cash) and cash > 0:
        cash_to_debt = 2.0      # no debts and cash available -> best case
    else:
        cash_to_debt = np.nan

    return {
        "years_with_data": len(g),
        "first_year": int(years[0]),
        "emp_cagr": emp_s["cagr"],
        "emp_recent": emp_s["recent"],
        "emp_consistency": emp_s["consistency"],
        "to_cagr": to_s["cagr"],
        "to_recent": to_s["recent"],
        "prod_cagr": prod_s["cagr"],
        "margin_ref": margin[ref_idx],
        "margin_avg": margin_avg,
        "debt_ratio": debt_ratio,
        "cash_to_debt": cash_to_debt,
    }


def pct_rank(s: pd.Series, higher_is_better: bool = True) -> pd.Series:
    """Percentile rank (0-1) inside the filtered group; missing -> neutral 0.5."""
    return s.rank(pct=True, ascending=higher_is_better).fillna(0.5)


def compute_score(m: pd.DataFrame, n_years_total: int) -> pd.Series:
    parts = {
        key: pct_rank(m[key]) for key in
        ["emp_cagr", "emp_recent", "emp_consistency", "to_cagr", "to_recent",
         "margin_ref", "margin_avg", "prod_cagr", "cash_to_debt"]
    }
    parts["debt_ratio"] = pct_rank(m["debt_ratio"], higher_is_better=False)
    parts["history"] = ((m["years_with_data"] - 1) / max(n_years_total - 1, 1)).clip(0, 1)
    score = sum(WEIGHTS[k] * parts[k] for k in WEIGHTS)
    return (100 * score).round(1)


# ------------------------------- output ------------------------------------
DETAIL_LABELS = {
    "years_with_data": ("Ani cu date", "0"),
    "first_year": ("Primul an cu date", "0"),
    "emp_cagr": ("Crestere medie anuala salariati", "0.0%"),
    "emp_recent": (f"Crestere salariati {REFERENCE_YEAR - 1}-{REFERENCE_YEAR}", "0.0%"),
    "emp_consistency": ("Ani cu crestere salariati (pondere)", "0%"),
    "to_cagr": ("Crestere medie anuala CA", "0.0%"),
    "to_recent": (f"Crestere CA {REFERENCE_YEAR - 1}-{REFERENCE_YEAR}", "0.0%"),
    "prod_cagr": ("Crestere medie CA / salariat", "0.0%"),
    "margin_ref": (f"Marja neta {REFERENCE_YEAR}", "0.0%"),
    "margin_avg": ("Marja neta medie (ultimii 3 ani)", "0.0%"),
    "debt_ratio": ("Grad indatorare (datorii / active)", "0.0%"),
    "cash_to_debt": ("Lichiditate (numerar / datorii)", "0.00"),
}
SCORE_COL = "Scor angajare (0-100)"


def write_output(src: Path, dst: Path, result: pd.DataFrame, formats: dict):
    shutil.copy2(src, dst)
    print(f"Copy created: {dst}")

    info = pd.DataFrame(
        [(k, DETAIL_LABELS.get(k, ("Istoric (ani cu date / total ani)",))[0], w)
         for k, w in WEIGHTS.items()],
        columns=["Componenta", "Descriere", "Pondere"],
    )

    with pd.ExcelWriter(dst, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        result.to_excel(writer, sheet_name=NEW_SHEET_NAME, index=False)
        info.to_excel(writer, sheet_name=INFO_SHEET_NAME, index=False, startrow=0)

        ws = writer.sheets[NEW_SHEET_NAME]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        header_fill = PatternFill("solid", start_color="DDEBF7")
        for idx, header in enumerate(result.columns, start=1):
            letter = get_column_letter(idx)
            cell = ws.cell(row=1, column=idx)
            cell.font = Font(bold=True)
            cell.fill = header_fill
            ws.column_dimensions[letter].width = 45 if header == COL_NAME else max(14, min(len(str(header)) + 2, 38))
            fmt = formats.get(header)
            if fmt:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row=row, column=idx).number_format = fmt

        wi = writer.sheets[INFO_SHEET_NAME]
        for cell in wi[1]:
            cell.font = Font(bold=True)
        for row in range(2, wi.max_row + 1):
            wi.cell(row=row, column=3).number_format = "0%"
        wi.column_dimensions["A"].width = 18
        wi.column_dimensions["B"].width = 42
        notes_row = wi.max_row + 2
        notes = [
            "Fiecare componenta este transformata in percentila (0-1) fata de celelalte firme filtrate;",
            "valorile lipsa (ex. firma are doar anul de referinta) primesc valoarea neutra 0,5.",
            "Scor = 100 x suma(pondere x percentila). Scorul este relativ la grupul filtrat.",
            f"Filtre: date financiare in {REFERENCE_YEAR}, salariati > {MIN_EMPLOYEES}, "
            f"cifra de afaceri > {MIN_TURNOVER:,}.",
        ]
        for i, text in enumerate(notes):
            wi.cell(row=notes_row + i, column=1, value=text)


def main():
    src = Path(INPUT_PATH)
    if not src.exists():
        raise FileNotFoundError(f"File not found: {src}")
    dst = Path(OUTPUT_PATH) if OUTPUT_PATH else src.with_name(f"{src.stem}_filtrat{src.suffix}")

    xls = pd.ExcelFile(src, engine="openpyxl")
    year_sheets = sorted(
        (s for s in xls.sheet_names
         if re.fullmatch(r"\s*\d{4}\s*", s) and FIRST_YEAR <= int(s) <= REFERENCE_YEAR),
        key=lambda s: int(s),
    )
    print(f"Using sheets: {', '.join(year_sheets)}")
    if str(REFERENCE_YEAR) not in [s.strip() for s in year_sheets]:
        raise ValueError(f"Sheet '{REFERENCE_YEAR}' not found. Sheets: {xls.sheet_names}")

    frames = []
    for sheet in year_sheets:
        print(f"Reading sheet {sheet} ...")
        frames.append(load_year(xls, sheet))
    xls.close()

    panel = pd.concat(frames, ignore_index=True)
    panel = panel[panel["HAS_DATA"]]

    ref = panel[panel["YEAR"] == REFERENCE_YEAR]
    selected = ref[(ref[COL_EMP] > MIN_EMPLOYEES) & (ref[COL_TURNOVER] > MIN_TURNOVER)]
    print(f"Companies with data in {REFERENCE_YEAR}: {len(ref)}; after filters: {len(selected)}")
    if selected.empty:
        print("No company matches the filters - nothing to write.")
        return

    history = panel[panel[COL_CUI].isin(selected[COL_CUI])]
    rows = [{COL_CUI: cui, **company_metrics(g, REFERENCE_YEAR)}
            for cui, g in history.groupby(COL_CUI)]
    metrics = pd.DataFrame(rows).set_index(COL_CUI)
    metrics[SCORE_COL] = compute_score(metrics, len(year_sheets))

    result = (
        selected[[COL_NAME, COL_CUI, COL_TURNOVER, COL_EMP]]
        .merge(metrics, left_on=COL_CUI, right_index=True, how="left")
    )
    # Write CUI as a number when possible (avoids "number stored as text")
    result[COL_CUI] = result[COL_CUI].map(lambda x: int(x) if str(x).isdigit() else x)

    detail_cols = list(DETAIL_LABELS) if INCLUDE_DETAIL_COLUMNS else []
    result = result[[COL_NAME, COL_CUI, COL_TURNOVER, COL_EMP, SCORE_COL] + detail_cols]
    result = result.rename(columns={k: v[0] for k, v in DETAIL_LABELS.items()})
    result = result.sort_values(SCORE_COL, ascending=False).reset_index(drop=True)

    formats = {COL_TURNOVER: "#,##0", COL_EMP: "#,##0", SCORE_COL: "0.0"}
    formats.update({label: fmt for label, fmt in DETAIL_LABELS.values()})

    write_output(src, dst, result, formats)
    print(f"Done. Sheet '{NEW_SHEET_NAME}' written with {len(result)} companies.")


if __name__ == "__main__":
    main()