# CRM pipeline follow-up automation

Monthly sales-pipeline follow-up, automated end to end with **Power Automate, Office Scripts (TypeScript), Excel Online and SharePoint**. It runs on top of a CRM report subscription, with no API access and no admin rights.

> Portfolio version of a process I built and run in production at a wholesale telecom company. Names, products, sites, systems and data have been replaced. The sample data is synthetic.

## The problem

Every month, 17 sales reps had to update comments and a realistic win probability on their open opportunities before a management committee. The process was manual: someone exported the CRM report, cleaned it in Excel, emailed it around, chased replies one by one and rebuilt the committee tables by hand.

## What the automation does

```mermaid
flowchart LR
  A[CRM report subscription<br>daily .xlsx by email] --> B[Flow 1: save to SharePoint]
  B --> C[01_FormatReport<br>clean, validate, protect]
  C --> D[Flow 2 · day 2<br>monthly file + email to reps]
  D --> E[Reps fill in<br>Comments + Real Prob]
  E --> F[Flow 3 · day 7<br>03_PendingByOwner<br>personal reminders]
  F --> G[Flow 4 · day 8<br>02 Export → 04 Update →<br>05 Tables → 06 Summary]
  G --> H[Committee tables<br>+ summary email]
```

| Script | Role |
|---|---|
| `01_FormatReport.ts` | Turns the raw CRM attachment into a clean table: finds the header, removes merged cells, titles and totals, validates the 14 expected columns (tolerating column reordering and header aliases), converts text dates to real dates, sorts by owner, adds the two input columns with an A/M/B (high/medium/low) dropdown and row colours, and protects everything else. |
| `02_ExportData.ts` | Reads the latest daily report and returns its CRM data as JSON, without the reps' columns. |
| `03_PendingByOwner.ts` | For each owner, returns the opportunities that still lack a comment or a probability, as an HTML table ready for the email. |
| `04_UpdateMonthlyFile.ts` | Replaces the CRM data in the monthly file **without losing what the reps wrote**: their input is matched back by Opportunity ID. Opportunities that left the report are archived to a separate sheet with the date. |
| `05_CommitteeTables.ts` | Builds the three committee tables (two product segments plus "key deals" ≥ 1M FCV or ≥ 15 kW) with totals by probability. |
| `06_ManagementSummary.ts` | Produces the HTML summary for management: committee totals and completion status per rep. |

The flows are documented step by step in [`power-automate/FLOWS.md`](power-automate/FLOWS.md).

## Results (first real cycle)

- 66 of 86 opportunities (77 %) updated on time by the 17 reps.
- 4 flows and 6 scripts in production.
- The committee tables match the manual ones to the cent.
- 70 of 70 rep comments kept across a data refresh.

## Engineering notes

- **Defensive by design.** Every script validates its input and returns a clear message instead of failing silently: missing columns, an already formatted file, an empty report, unrecognised dates.
- **Robust to report changes.** Column letters are computed from the actual header, so new columns or reordering in the CRM report don't break the chain.
- **Locale-safe dates.** Dates are written as Excel serial numbers, not text, because Excel for the web in a US locale read `09/12/2026` as 12 September.
- **No credentials anywhere.** Scripts only touch the open workbook; recipients live in a SharePoint table.

## Try it

1. Open `sample-data/crm_open_opportunities_sample.csv` in Excel for the web and save it as `.xlsx`.
2. Go to **Automate → New script**, paste `office-scripts/01_FormatReport.ts` and run it.
3. Run `03_PendingByOwner.ts` or `05_CommitteeTables.ts` on the result.

## Stack

Power Automate (cloud) · Office Scripts / TypeScript · Excel Online · SharePoint · Outlook · CRM report subscriptions

---
Built by Marcel Dias with Claude as a development copilot. I'm not a programmer: I automate business processes.
