# Customer Support SLA Dashboard | Excel

A customer support manager wants to know which queue to review first for missed resolution targets. This standalone Excel case study compares queues and monthly performance by ticket opening month. The dataset is entirely synthetic; there are no real customers or company records.

![Dashboard overview: closed-ticket SLA by queue](preview.svg)

## Findings

- 549 of 600 tickets closed. 213 of those closed within target (38.8%); 51 were still open.
- Technical ranked last (25.2%, 98 misses). Review triage and escalation there first. The data does not establish a cause.
- Overall monthly attainment went from 25.3% in January to 51.1% in June; compare monthly ticket mix before interpreting this as a process change.

Queue | Tickets | Closed | Met | SLA met
--- | ---: | ---: | ---: | ---:
Billing | 147 | 137 | 52 | 38.0%
Delivery | 156 | 143 | 69 | 48.3%
Accounts | 146 | 138 | 59 | 42.8%
Technical | 151 | 131 | 33 | 25.2%

## Open and explore

1. Open **Support SLA Dashboard.xlsx** in Excel. The Dashboard sheet has KPI formulas and a queue chart.
2. On **Tickets**, filter by queue, status, and priority. SLA target is assigned by priority with VLOOKUP; IF then labels the outcome.
3. **Queue Analysis** and **Monthly Trend** use COUNTIF(S), AVERAGEIFS, and IFERROR. Change a resolution time in a closed row and verify that its outcome and the summary update.
4. Use the CSV outputs to independently check the workbook. Run node build.js from this folder if you want to regenerate the original synthetic data, workbook and outputs. No npm dependencies.

## Definitions and caveats

- One row per ticket. Resolution hours are elapsed hours, not working hours. Urgent: 8h; High: 16h; Normal: 32h. Exactly on target counts as met.
- SLA attainment = closed in target / all closed tickets. Open tickets were intentionally excluded; a real operational dashboard should separately track open age and overdue risk.
- The monthly cohort uses the month the ticket opened, not the month it closed. The simulator deliberately varies the queue timing and the latest-month open share.
- Workbook example ranges cover the supplied 600 rows; extend ranges or convert to structured table references to append new records.

## Practice before listing it

Rerun the totals, explain why open tickets are excluded, then add a new cut (for example, a queue-by-priority breakdown or an open-ticket aging view). Describe only the work you personally completed.
