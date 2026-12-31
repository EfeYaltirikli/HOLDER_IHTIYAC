# Holder need calculator

Excel workbook that finds how many of each tool holder you need for any split of parts over machines. Formulas only, no macros.

1. Download `HOLDER_IHTIYAC.xlsx` and open it in Excel.
2. Click **Enable Editing**. The results stay empty until you do.
3. Fill in the yellow cells on `Inputs` and `Fixtures`, then read `Results`.
4. To check your own machine splits, use `Scenarios`.

The data in the file is only an example. The `README` sheet explains every field.

`build.py` creates the workbook again (needs Python and `openpyxl`). It overwrites the Excel file next to it, so keep your filled-in copy under another name.
