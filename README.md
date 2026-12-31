# Holder need calculator

Excel workbook that estimates how many of each tool holder you need, for two machine types. Formulas only, no macros. The file is empty: paste your own table.

1. Download `HOLDER_IHTIYAC.xlsx`, open it in Excel and click **Enable Editing**.
2. `PASTE`: paste your whole table (both machine types together) on cell B1.
3. `PARTS`: type the number of machines of each type, and give parts that share a fixture the same fixture group (separate for each machine type).
4. `SCENARIOS`: make your own scenarios with priorities or fixed machine numbers (optional).
5. `RESULTS`: read the estimated need (the average of the scenarios) and the missing holders.

The `README` sheet in the file explains the rules.

`build.py` creates the empty workbook again (needs Python and `openpyxl`). It overwrites the Excel file next to it, so keep your filled-in copy under another name.
