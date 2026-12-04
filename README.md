# FinSight MVP — Excel Reconciliation

A beginner-friendly local web app for reconciling two Excel `.xlsx` files.

## Included in this MVP
- Upload two Excel files.
- Select a worksheet from each workbook.
- Enter a natural-language description of the task.
- Select the matching key column in each file.
- Match records using normalized key values.
- List rows found only in File 1 or File 2.
- Compare common column names and report differences.
- Download an Excel workbook with `Summary`, `Matched`, `Only_in_File1`, `Only_in_File2`, and `Differences` sheets.

## Important limitations
- The request text is recorded in the report but is **not interpreted by an AI model** in this version.
- You must choose the matching columns and comparison option manually.
- Repeated keys are paired by occurrence order. If duplicate records are reordered, the pairings may be wrong. Check the report.
- This is a prototype, not an audited accounting system. Review results before using them for financial decisions.
- No user accounts, subscriptions, payment processing, or cloud persistence are included.
- Use synthetic or anonymized data while testing. Do not upload confidential financial data to an unreviewed deployment.

## Windows 11 + VS Code setup

1. Install Python 3.11 or 3.12 from https://www.python.org/downloads/ and enable **Add Python to PATH** during installation.
2. Extract this ZIP to a folder, for example `C:\FinSight_MVP`.
3. Open that folder in VS Code.
4. Open **Terminal → New Terminal**.
5. Create a virtual environment:

   ```powershell
   py -m venv .venv
   ```

6. Activate it:

   ```powershell
   .\.venv\Scripts\Activate.ps1
   ```

   If PowerShell blocks activation, use Command Prompt in VS Code instead:

   ```bat
   .venv\Scripts\activate.bat
   ```

   Or run the app with the virtual-environment Python directly, without activation:

   ```powershell
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   .\.venv\Scripts\python.exe -m streamlit run app.py
   ```

7. Install packages:

   ```powershell
   python -m pip install --upgrade pip
   pip install -r requirements.txt
   ```

8. Start the website locally:

   ```powershell
   python -m streamlit run app.py
   ```

9. Streamlit will show a local URL, normally `http://localhost:8501`. Open it in your browser.

## Quick test data

Create two small Excel files with a worksheet named `Sheet1`.

### file1.xlsx

| ItemCode | ItemName | Price |
|---|---|---:|
| A100 | Tea | 100 |
| A200 | Coffee | 250 |
| A300 | Sugar | 80 |

### file2.xlsx

| ItemCode | ItemName | Price |
|---|---|---:|
| A100 | Tea | 100 |
| A200 | Coffee | 260 |
| A400 | Rice | 140 |

In the app:
- File 1 key: `ItemCode`
- File 2 key: `ItemCode`
- Keep common-column comparison enabled.
- Request: `Match by item code, compare item names and prices, and list items missing from either file.`

Expected high-level result:
- A100 pairs with A100 and has no field differences.
- A200 pairs with A200 and reports the price difference.
- A300 appears only in File 1.
- A400 appears only in File 2.

## Troubleshooting

- `py` is not recognized: reinstall Python and enable PATH, or use `python` instead of `py`.
- `streamlit` is not recognized: activate the virtual environment and run `python -m streamlit run app.py`.
- Package installation fails: check internet connectivity and try the command again.
- Excel file fails: ensure it is a valid `.xlsx` file, not a renamed `.xls` or password-protected workbook.
