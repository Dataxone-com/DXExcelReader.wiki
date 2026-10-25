# DX Excel Reader

**A free, standalone Windows app that opens the CSV files Excel refuses.**

50 GB+ files. Over 100,000,000 rows. Around 35 MB of RAM.
No Microsoft Office required, no installer, no licence key, no account.

[**⬇ Download for Windows**](https://github.com/Dataxone-com/DXExcelReader/releases/download/2.5/DXExcelReader.exe) ·
[Product page](https://dataxone.com/free-large-csv-and-excel-viewer-for-windows.html) ·
[Report a bug](mailto:tools@dataxone.com)

---

## The problem

Conventional spreadsheet software loads an entire file into memory and stops
at 1,048,576 rows. So the export your database produced, the log your server
wrote and the CSV a colleague sent all fail to open — usually on the one
machine where you actually need to look at them.

DX Excel Reader streams instead of loading. It indexes sparse byte-offset
checkpoints along the file and keeps only the rows currently on screen in a
bounded LRU page cache. Jumping to row 50,000,000 takes milliseconds and uses
roughly 35 MB of RAM rather than tens of gigabytes.

---

## What it does

| | |
|---|---|
| **100,000,000+ rows** | × 16,384 columns (A to XFD) |
| **50 GB+ files** | Sparse byte-offset FileStream with LRU page cache |
| **~35 MB RAM** | Typical footprint while scrolling a 50 GB file |
| **138+ formulas** | Across 8 categories, calculated live |
| **Single .exe** | No installer, no admin rights, no Office |

### Everything a spreadsheet should do
- Full keyboard parity with Excel and Google Sheets — `Ctrl+C/V`,
  `Ctrl+Shift+V`, `Ctrl+Z/Y`, `Ctrl+Arrow` edge jumping, `Ctrl+Shift+L`,
  `F2`, `F4`, `Alt+=`
- Point-and-click formula ranges, freeze panes, split views
- Sort A→Z / Z→A and multi-column AutoFilter with a searchable
  unique-value checklist — summary TOTAL rows stay pinned at the bottom
- Find / Replace / Go To, conditional data bars, live status-bar
  SUM, AVERAGE and COUNT
- Show/hide every toolbar from one menu

### 138+ built-in functions
Math & Trig · Statistical · Logical · Lookup & Reference · Text ·
Date & Time · Financial — including `SUM`, `SUMIF`, `SUMIFS`, `SUBTOTAL`,
`VLOOKUP`, `HLOOKUP`, `XLOOKUP`, `INDEX`, `MATCH`, `MEDIAN`, `STDEV`,
`PMT`, `NPV`. The Insert Function wizard explains every argument.

### Native database connectors
Connect to **MySQL**, **MariaDB** and **PostgreSQL** with no ODBC driver to
install. Browse schemas, stream millions of query rows into a worksheet, or
export the active sheet into a new or existing table.

### Formats

| Family | Extensions |
|---|---|
| Microsoft Excel | `.xlsx` `.xls` `.xlsm` `.xlsb` |
| OpenDocument | `.ods` |
| Delimited text | `.csv` `.tsv` `.tab` `.txt` `.dat` `.log` |
| Structured | `.json` `.xml` `.html` `.sql` |
| Export | Native vector `.pdf`, high-DPI chart `.png` |

Plus an interactive Chart Studio — column, bar, line, pie and area.

---

## Who it's for

- **Developers and DevOps** — inspect CSV dumps, application logs and
  database exports on servers where Office was never installed
- **Data and BI analysts** — open and slice datasets past the row ceiling
  without first writing a Python or SQL script just to take a look
- **Database administrators** — run ad-hoc queries, edit results in a grid,
  export clean tables to xlsx, csv, sql or PDF
- **Enterprise and IT teams** — one lightweight executable across restricted
  or VDI environments, per-user file associations, no admin rights

---

## Install

1. Download the latest release.
2. Run `DXExcelReader.exe`. There is nothing to install.
3. Optionally register it as the default handler for `.xlsx`, `.xls`,
   `.csv`, `.tsv` and `.ods` from **Settings → File Associations**
   (per user — no administrator account needed).

**Requirements:** Windows 10, Windows 11 or Windows Server, 64-bit.

---

## Screenshots

| | |
|---|---|
| ![Workspace](docs/images/workspace.png) | ![Sort and filter](docs/images/filter.png) |
| **Workspace and formula engine** | **Sort and AutoFilter** |
| ![100M rows](docs/images/stream.png) | ![Database](docs/images/database.png) |
| **100M rows and Chart Studio** | **Database connector and functions** |

---

## It complements Excel, it does not replace it

If a workbook opens happily in Excel and you have Excel, use Excel.

DX Excel Reader earns its place when the file is too large for Excel to
open, when Office is not installed or not permitted on the machine, or when
you want a fast look at a CSV without waiting for a full office suite to
start.

---

## Feedback

Found a bug or want a feature? Email **tools@dataxone.com** — we read
everything that arrives.

---

Built and maintained by [Dataxone Consulting](https://dataxone.com/) ·
Free to use, provided as is, without warranty.