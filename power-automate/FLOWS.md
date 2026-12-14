# Power Automate flows

Five cloud flows connect the CRM report, SharePoint, the Office Scripts and Outlook. No flow uses premium connectors, custom APIs or admin rights: the only data source is a scheduled CRM report delivered by email.

| # | Flow | Trigger | What it does |
|---|---|---|---|
| 0 | CRM report subscription | Daily at 16:00 (CRM side) | The CRM emails the open-opportunities report as an `.xlsx` attachment. This replaces an API connection that was not available. |
| 1 | Save report | *When a new email arrives (V3)*: attachments only, subject contains `Open Opps` | For each attachment ending in `.xlsx`: **Create file** in the SharePoint folder `Seguimiento Pipeline`, then **Run script** `01_FormatReport` on it. Signature images are ignored. |
| 2 | Send to sales reps | Manual button, run on day 2 | Takes the newest report in the folder (excluding the recipients workbook), copies it to `Comerciales/Pipeline_Seguimiento_yyyy-MM.xlsx` and emails the link to every sales rep. The monthly file name makes a second run in the same month fail on purpose, so it never overwrites comments. |
| 3 | Reminder | Manual button, run on day 7 | **Run script** `03_PendingByOwner` → **List rows** from the `Destinatarios` table → for each owner, **Filter array** by name → send one email with only that rep's pending rows as an HTML table. If a rep has no email in the table, the flow alerts the process owner instead. |
| 4 | Monthly update | Manual button, run on day 8 | **Run script** `02_ExportData` on the latest daily report → `04_UpdateMonthlyFile` on the monthly file (refreshes CRM data, keeps rep input) → `05_CommitteeTables` → `06_ManagementSummary` → summary email to management with the totals and a link to the file. |

## Design decisions

- **Recipients live in a table, not in the flows.** The `Destinatarios` table (columns `Propietario`, `Email`) is the only place to edit when the sales team changes.
- **One file per month.** *Create file* fails if someone has the target file open in Excel for the web, so the flow writes a new monthly file instead of overwriting.
- **Scripts return text, not exceptions.** `01_FormatReport` returns its errors as text. A run that shows *Succeeded* still needs the returned message checked.
- **File ID, not item ID.** *Run script* needs the SharePoint `body/Id` from *Get file metadata using path*; the numeric item ID gives "Workbook not found".
- **List folder only.** *Get files (properties only)* needs *Limit Entries to Folder* enabled, otherwise it returns an empty list.
- **Links in email bodies** have to be built as an expression with `concat('<a href="…">…</a>')`. Typed as plain text, they show up as code.

## Useful expressions

```text
Monthly file name:
concat('Pipeline_Seguimiento_', formatDateTime(convertFromUtc(utcNow(),'Romance Standard Time'),'yyyy-MM'), '.xlsx')

Exclude the recipients workbook (Get files, Filter Query):
FSObjType eq 0 and FileLeafRef ne 'Destinatarios.xlsx'

Recipient for one owner (inside Apply to each):
first(body('Filter_array'))?['Email']
```
