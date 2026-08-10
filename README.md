# Excel VBA Reporting Automation Toolkit

A production-grade VBA toolkit that automates the full daily operational
reporting cycle: **consolidate → clean → refresh → format → export → email**.

Built from real-world reporting workflows in operations environments
(daily KPI/SLA reports, multi-source CSV exports, PDF distribution to
stakeholders), packaged as clean, reusable and interview-ready code.

---

## What it does

Point the toolkit at a folder of daily exports (CSVs or workbooks) and run
one macro. It will:

1. **Consolidate** every file in the folder into a master sheet, tagging
   each row with its source file.
2. **Clean** the data: trim whitespace, deduplicate rows, normalize date
   and text columns.
3. **Refresh** all external connections and PivotTables synchronously.
4. **Format** the report sheet with a corporate template (styled header,
   banded rows, borders, frozen panes, autofilter).
5. **Export** the report to a dated, print-ready PDF.
6. **Email** the PDF through Outlook with a configurable subject/body.
7. **Log** every step (with timestamps and error details) to a `RunLog`
   worksheet.

## Architecture

```
                        RunDailyReport (modMain)
                                 │
        ┌──────────────┬─────────┼──────────┬──────────────┐
        ▼              ▼         ▼          ▼              ▼
  Consolidate      Clean     Refresh    Format/Export    Email
  (modConsol.)  (modData    (modReporting)            (modEmail)
                  Cleaning)
        └──────────────┴─────────┼──────────┴──────────────┘
                                 ▼
                     modUtils (shared services)
              performance toggles · centralized errors
              RunLog sheet · file/folder helpers
```

| Module | Responsibility |
|---|---|
| `modMain.bas` | Orchestrator (`RunDailyReport`) with top-level error control |
| `modConsolidation.bas` | Merge all CSV/XLSX files from a folder into a master sheet |
| `modDataCleaning.bas` | Trim, deduplicate, normalize dates and text |
| `modReporting.bas` | Refresh data, apply corporate formatting, export to PDF |
| `modEmailAutomation.bas` | Send the PDF via Outlook (late binding, no reference needed) |
| `modUtils.bas` | Performance toggles, centralized error handling, RunLog |

## Getting started

### Requirements

- **Excel 2016 or later** (Windows; Outlook required only for the email module)
- No COM references to configure: Outlook access uses **late binding**
- Macro-enabled workbook (`.xlsm`)

### Importing the modules

1. Open your workbook (or a new one) and save it as `.xlsm`.
2. Press `Alt + F11` to open the VBA editor.
3. **File → Import File…** (`Ctrl + M`) and select each `.bas` file
   from `src/`.
4. Adjust the configuration constants at the top of the modules
   (`SOURCE_FOLDER`, `OUTPUT_FOLDER`, `DEFAULT_RECIPIENTS`, …) to match
   your environment.
5. Save. The modules are now part of the workbook.

### Usage

From the Macros dialog (`Alt + F8`), a button, or the VBA editor:

```vba
' Full pipeline: consolidate -> clean -> report -> PDF -> email
RunDailyReportMacro

' Or call individual stages:
Dim rows As Long
rows = ConsolidateFolder("C:\Reports\Incoming", ThisWorkbook)

CleanDataSheet ThisWorkbook.Worksheets("Master")

Dim pdf As String
pdf = BuildReport(ThisWorkbook)

SendReportByEmail pdf, "manager@company.com", _
    "Weekly KPI Report - {DATE}", _
    "Hi,{vbCrLf}Attached is the report for {DATE}."
```

The report sheet is expected at `Report` and the consolidated data at
`Master` (both names are constants — change once, applies everywhere).

### Scheduling it

Wrap `RunDailyReport` in a one-line VBScript shim and call it from
Windows Task Scheduler for a fully unattended daily run.

## Design decisions

- **Centralized error handling.** Every public procedure follows the same
  pattern: `On Error GoTo` → `HandleError` → cleanup → `Resume` to a
  single exit point. Errors are logged (number, description, module) and
  surfaced to the user exactly once. No scattered `MsgBox` calls, no
  silent `On Error Resume Next` left behind.

- **Performance toggles as a matched pair.** `OptimizeAppSettings`
  snapshots `ScreenUpdating`, `EnableEvents` and `Calculation`, and
  `RestoreAppSettings` puts them back — **always**, because restore sits
  in the cleanup block that runs on both the success and the failure
  path. The orchestrator restores them once more as a safety net, so a
  failed run never leaves Excel with events disabled or manual
  calculation stuck on.

- **Array-based data transforms.** Cleaning routines read the range into
  a Variant array, transform in memory and write back in one shot. On
  real datasets this is the difference between seconds and minutes.

- **Late binding for Outlook.** `CreateObject("Outlook.Application")`
  works across Outlook versions and survives "missing reference" issues
  when the workbook travels between machines. Early binding is one
  checkbox away if you want IntelliSense during development.

- **Configuration as constants, not magic strings.** Paths, sheet names,
  recipients and templates live at the top of each module. Rebranding or
  re-pointing the toolkit to a new environment is a 30-second edit.

- **Everything is logged.** A `RunLog` sheet captures timestamp, level,
  module and message for every run — the same "leave an audit trail"
  discipline expected from scheduled Power Automate flows.

## Project structure

```
excel-vba-automation/
├── README.md
├── MARKET-FIT.md              # Where this toolkit fits today: industries & use cases
└── src/
    ├── modMain.bas            # Orchestrator
    ├── modConsolidation.bas   # Multi-file consolidation
    ├── modDataCleaning.bas    # Trim / dedupe / normalize
    ├── modReporting.bas       # Refresh / format / PDF export
    ├── modEmailAutomation.bas # Outlook distribution
    └── modUtils.bas           # Perf toggles, error handling, logging
```

## License

MIT — use it, adapt it, ship it.
