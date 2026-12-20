# Personal Excel Data Manager

Personal-use Excel automation dashboard (Streamlit + pandas). **Everything runs locally on your computer.** No data is sent anywhere.

## Run on your laptop (Windows)
1. Install Python 3.10+ from python.org (tick *Add Python to PATH*).
2. Download this repo (Code -> Download ZIP) and unzip it.
3. Double-click **`run.bat`**. First run installs packages (internet needed once). The app opens at http://127.0.0.1:8501

Mac/Linux: `bash run.sh`

## Daily use
1. **Option 1 - Master Data:** upload the Master workbook once (it is remembered). Choose which sheets (BA/BSc/BCom...) form Master.
2. Open sidebar **Column mapping** once: Enrollment/ID columns, District, College, Course. Saved automatically.
   If Excel dropped leading zeros in one file, set *Pad IDs* to the full width (e.g. 8).
3. **Option 3:** upload today's Samarth Portal file, choose join type, press *Run* and download the Excel report.
4. **Option 2:** pick any formula/analysis from the dropdown, choose columns, *Execute*, download.
5. **Option 4:** one standalone file - clean, dedupe, split names, find/replace, filter, group, summaries.
6. **Option 5:** type an instruction in English/Hindi/Hinglish. If a column is missing/ambiguous it asks first.

"Logged in" = student's ID is present in Current Data (or, optionally, a Current column has the values you choose).

## Privacy
- Uploaded files are stored as copies in `data/` (git-ignored). Originals are never modified.
- Sidebar -> *Privacy & temporary files* deletes uploads; option 1 can remove Master + backups.
- The AI box is a **local rule-based interpreter**; it supports the request types listed in the app and refuses anything else instead of guessing. No external API is used.
- `.gitignore` blocks `data/`, `*.xlsx`, `*.xls`, `*.csv` and secrets. Never commit student data.

## Limits
- Date/number cells are read as text exactly as stored; leading zeros already lost inside Excel can only be restored with the Pad option.
- Course grouping (BA/BSc/BCom/Other) is inferred from the text of the chosen column or the sheet name.
- One Excel sheet holds at most 1,048,575 rows.

## Tests
`pip install pytest` then `python -m pytest tests -q` (uses generated sample data, never real data).
