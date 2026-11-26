# MCH Tracer Summary

Turns one or MORE Excel workbooks of Nursing Tracers (each workbook can hold many
worksheets, one worksheet per unit) into ONE Tracer Summary report, using the Tracer Summary template that is built into the
project. Uploaded files are only read, never changed.

## How to use (Windows)

1. Install Python 3.9 or newer from https://www.python.org/downloads/
   (tick **"Add python.exe to PATH"** in the installer).
2. Extract the ZIP to any folder.
3. Double-click **run.bat**. The first time, it installs Flask, openpyxl and Pillow (needs internet once).
   Your browser opens at http://127.0.0.1:5051. Keep the black window open while you work; close it to stop.
4. **Upload Multiple Tracer Excel Files** – select one or several workbooks at once (or drag them in).
   Use **+ Add more files** to add more, and **×** to remove a file before exporting.
5. **File Name** – the name of the exported file (default `TRACER SUMMARY`).
6. Click **EXPORT**, then **DOWNLOAD**.

## Which worksheets are used

Every worksheet of every uploaded workbook is checked, workbook by workbook.
All valid tracer worksheets from ALL workbooks go into ONE summary, in upload order
(workbook 1's sheets first, then workbook 2's, …).
A workbook that cannot be opened is reported and skipped; the others are still exported.
The same file uploaded twice is flagged as a duplicate so you can remove it. A worksheet is treated as a Nursing Tracer
only when its own checklist header is found (No / STD No. / Checklist items / T.M /
Scoring / Notes). Worksheet names are never used to decide.

| Worksheet | What happens |
|---|---|
| Tracer checklist, filled in | Processed → one row in the summary |
| Supporting sheet (e.g. `Lists`, `Reference`, `Instructions`) | Skipped, listed in the log |
| Tracer layout but completely blank (no unit in C6, no scores) | Skipped as an unused spare sheet, listed in the log |
| Tracer with missing / unreadable required data (e.g. scores but no unit in C6) | Reported as an error and left out; all other worksheets are still exported |

## Extraction rules (unchanged)

| Summary column | Source |
|---|---|
| SN | 1, 2, 3 … |
| Unit/Ward | Cell **C6** of each worksheet (may differ from the worksheet name, e.g. sheet `P2EF` → `P2E-G2B`) |
| Tracer Score (%) | The worksheet's own Final Score (`Final score: 92.37%` in H6). If the file has no saved formula result, the score is calculated with the tracer's own formula from the item scores. |
| Significant Findings | Every item scored **0** or **1**, written as `STD No. — Notes`, or `STD No. — Checklist item` when Notes is empty. All findings of one worksheet go in **one cell**, one per line (Wrap Text on, row height adjusted). Items scored 2 or NA are excluded. |
| Action Plan Submitted / Evidence of Implementation Submitted | Always blank |

**One worksheet = one unit = one summary row** – also when the same unit appears in several workbooks (e.g. different months). Scores typed as text (`" 1 "`, `na`) are recognised.
Spaces and line breaks at the very start or end of a note are trimmed; the wording is kept exactly.

## The internal Tracer Summary template

`templates/tracer_summary_template.xlsx` is the master layout of every exported file
(logo, header, merged cells, fonts, colours, borders, column widths, row heights,
percentage format, print settings, sheet name).

- It is located from the project folder itself, so the tool finds it no matter where `run.bat` is started from.
- It is **only read**. Each export loads it into memory, fills a new workbook and saves that under a
  different name in `outputs/`. The tool refuses to save over the template, and after every export it
  confirms the template's SHA-256 fingerprint is unchanged ("Internal template unchanged" check).
- To change the layout in future, replace this one file with an updated template of the same structure.

After each export the tool re-opens the result and runs 27 checks (units, scores, all 0/1 findings with
their STD No., 2/NA excluded, one row per unit, blank action columns, template formatting, template unchanged).
They are listed under **Output checks** on the result.

## Project files

| File / folder | Purpose |
|---|---|
| `run.bat` | Start the tool on Windows |
| `app.py` | Web server (Flask). On Render: `gunicorn app:app --workers 1 --threads 4 --timeout 120` (one worker – progress is kept in memory) |
| `tracer_processor.py` | Finds the tracer worksheets and extracts unit, score and findings |
| `summary_writer.py` | Fills the template copy |
| `validator.py` | Checks the exported file |
| `excel_utils.py`, `core.py` | Helpers |
| `cli.py` | Optional command line: `python cli.py WORKBOOK1.xlsx WORKBOOK2.xlsx --out "TRACER SUMMARY.xlsx"` |
| `templates/index.html`, `static/` | Web page, styles, logo, fonts (Inter, IBM Plex Sans Arabic – SIL Open Font License) |
| `templates/tracer_summary_template.xlsx` | The internal Tracer Summary template |
| `uploads/`, `outputs/` | Temporary working folders. Each uploaded file gets a unique name; files are deleted when removed, when the tool starts, and after 2 hours unused |

© Wejdan Boharam. All Rights Reserved.
