# filtrare_scor_firme.py

**Summary**  
This script processes a multi-year Excel workbook of Romanian company financial data (sheets named 2016–2025), filters companies that meet specific size and health criteria in the reference year (2025), and generates a new workbook ranked by a composite "hiring-likelihood" score (0–100). It also includes a secondary sheet explaining the score's composition.

**Core Process**
1. **Preserves the original** by copying the file; all work is done on the copy.  
2. **Reads & normalizes** every year sheet, aligns companies across years using the CUI (unique tax ID), standardizes column names, and converts financial fields to numeric values.  
3. **Filters** the reference-year (2025) data to keep only companies that:  
   - Have at least one filled financial field,  
   - Have `Numar mediu de salariati` > 4,  
   - Have `Cifra de afaceri neta` > 10,000,000.  
4. **Builds multi-year profiles** for every surviving company, computing 10 trend/health indicators from the available history:  
   - Employee growth (CAGR, recent change, consistency)  
   - Turnover growth (CAGR, recent change)  
   - Turnover-per-employee productivity growth  
   - Reference-year and 3-year average net margin  
   - Debt-to-assets ratio and cash-to-debt liquidity  
   - Years of financial data available (reliability weight)  
5. **Ranks each indicator** as a percentile (0–1) within the filtered group (missing values default to neutral 0.5).  
6. **Calculates the final score** as `100 × Σ(weight × percentile)`, using predefined weights that total 1.0.  
7. **Writes output** to a new Excel file containing:  
   - `"Filtrate_Scor"`: The filtered companies, sorted descending by score, with columns for name, CUI, turnover, employee count, the numeric score, and (optionally) the 10 detail labels with their raw values. Columns are auto-sized and number-formatted.  
   - `"Scor_Explicatie"`: A table listing each score component, its descriptive label, and its weight, plus footnotes about percentile ranking and filter rules.

**Requirements** (as noted in the docstring): `pandas`, `openpyxl`.  
**Output path**: defaults to `<original_name>_filtrat.xlsx` beside the source file, or a custom path if `OUTPUT_PATH` is set.