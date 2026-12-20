# Cybersecurity Risk Assessment and Financial Impact Dashboard for Banking Enterprises

## Abstract

A fictional bank owns 525 systems across six departments. This project gives a reviewer two ways to prioritize work. The residual score describes severity on a fixed scale. Annual loss expectancy estimates financial exposure. The workbook also records deadlines and a simulated control check for each system. The committee can inspect an individual asset, compare departments and export a filtered brief.

## Problem statement and objectives

A list of red alerts cannot answer how much loss a control might prevent. A loss estimate alone can understate operational harm. The goals are to identify assets above appetite, estimate losses under explicit assumptions, assign overdue work and trace summary figures back to individual inputs. The project is intended for an interview demonstration.

## Architecture

The arrows show component dependencies. The following Mermaid diagrams render in a compatible Markdown viewer.

```mermaid
flowchart TD
  A[AssetEditor and CSV importer] --> B[Asset Inventory]
  A --> L[Audit Log]
  S[Settings] --> C[Excel formula sheets]
  B --> C
  C --> D[Dashboard and Risk Matrix]
  H[History] --> D
  C --> Q[Power Query RiskView]
  Q --> P[Shared pivot cache]
  P --> X[Pivot Explorer and slicers]
  D --> R[Reports]
  R --> E[PDF and CSV]
```

## Data flow

```mermaid
flowchart TD
  I[13 fields] --> V{Valid record and ID?}
  V -->|No| Z[Reject or restore batch]
  V -->|Yes| U[Write inventory slot and log event]
  U --> R[Calculate inherent and residual risk]
  U --> F[Estimate single and annual loss]
  U --> M[Check due date and evidence]
  R --> T[Filter and rank]
  M --> T
  F --> T
  T --> B[Review and export selected KPIs]
```

## Methodology and data dictionary

The seeded generator starts at 42. It samples an asset class, team and department, varies value around a class-specific baseline, and samples ratings, exposure, frequency, progress and evidence. Each month copies the original impact, varies likelihood by at most one level and assigns weaker control assumptions earlier in the year. December matches the opening inventory. This deliberately creates a downward tendency. Later edits affect current results only. No conclusion about real security improvement follows from this pattern.

| Inventory columns | Meaning and expected input |
|---|---|
| A through D | Stable letter-led ID, exact class and department from the dropdowns, fictional team |
| E | Asset value in USD from 1 to 1 billion |
| F and G | Likelihood and operational impact, whole numbers 1 to 5 |
| H and I | Estimated control effectiveness and fraction of value lost per event, both 0 to 1 |
| J | Expected events per year, 0 to 100. A value above 1 models recurrence. |
| K | Due date as Excel serial, e.g. 46022 for 31 Dec 2025. The worksheet displays a date. |
| L and M | Fraction completed and one illustrative evidence outcome, Pass or Gap |

Use 1 for rare or negligible, 3 for plausible or disruptive, and 5 for frequent or severe. Values 2 and 4 represent intermediate levels. Use a documented scenario when assigning ratings in a richer model. The sample draws operational impact independently of the dollar assumptions, so inconsistent ratings require review. The seven classes are ATM, Bank server, Customer database, Firewall, Cloud instance, Payment gateway and Workstation. CSV input is plain ASCII with a matching header, comma separators, no quoted fields, embedded commas or grouping separators. Percentages use fractional decimals.

## Worksheet guide

| Sheet | What to inspect |
|---|---|
| Dashboard | C3 and I3 filter eight cards, inherent counts, top ten residual rankings and three charts. A blank cohort has zero summaries. |
| Asset Inventory | Authoritative inputs in A4:M603. The 75 spare slots allow additions. Never sort the calculated sheets separately. |
| Risk Register | One row per slot. J is the selection flag, K gives a stable tie break. |
| Risk Matrix | Unweighted inherent counts. Read likelihood down the left, impact across the top. |
| Financial Impact Analysis | Gross and residual ALE per asset. Filter column G for large losses. |
| Mitigation Tracker | A closed action has progress 1. A due date equal to the review date is still on time. |
| Compliance Tracker | One illustrative evidence item per asset. Check gaps with the owner. |
| Audit Log | Macro events with time, local user, action, key and context. |
| Settings | B4:B6 hold increasing upper limits. B7 is the maximum accepted score. B8 anchors deadlines. D:H hold the control map. |
| Reports | Eight current measures and selection details. The PDF includes review guidance. The CSV contains measures and filters. |
| History | 525 rows per month. Month 1 means January 2025. |
| Summary | Chart data for band counts, high plus critical counts and original cohort means. |
| Query Output and Pivot Explorer | Optional Windows build. CleanRisks supplies department counts and class averages using one cache. |

## Formulas and worked example

Use the actual formula bar to trace references. The following are simplified equivalents for populated rows.

| Measure | Excel equivalent for first row |
|---|---|
| Inherent | =C4*D4 in Risk Register |
| Residual | =MAX(1,ROUNDUP(ROUND(E4*(1-'Asset Inventory'!H4),8),0)) |
| Reduction | =1-F4/E4 |
| Band | =IF(F4<=Settings!B4,"Low",IF(F4<=Settings!B5,"Medium",IF(F4<=Settings!B6,"High","Critical"))) |
| Appetite | =IF(F4>Settings!B7,"Above","Within") |
| SLE | =B4*C4 in Financial Impact Analysis |
| Gross ALE | =D4*E4 where E is ARO |
| Net ALE | =F4*(1-'Asset Inventory'!H4) |
| Modelled reduction in annual loss | =F4-G4 |
| Days late | =IF(D4=1,0,MAX(0,Settings!B8-C4)) in Mitigation Tracker |

Default bands are Low 1–5, Medium 6–10, High 11–15 and Critical 16–25. Rounding upward keeps a conservative integer score. The floor of 1 preserves the rating scale even under 100% effectiveness. This means score reduction may differ from financial reduction. Effectiveness reduces annual frequency once. No second discount applies to SLE. Annual loss is an expectation, not a maximum. Total exposure adds the individual expected amounts and assumes no duplicate counting of the same financial loss.

For DEMO01, likelihood 5 and impact 5 give 25. At 20% effectiveness residual risk is 20, above appetite. A $100,000 ATM at 40% exposure loses $40,000 per event. Half an event per year gives gross ALE $20,000 and net ALE $16,000. A review on 31 December puts the half-complete action two days late.

## Control interpretation and reading

The project author selected illustrative associations. For example a firewall rule review maps network controls to NIST infrastructure resilience. A payment logging check asks for a log sample. The local evidence field is synthetic, unverified and independent of effectiveness. Its percentage is passes divided by selected assets. There is no certification, audit opinion, formal equivalence, or claim that one item satisfies an entire requirement. A real scope review would require the applicable jurisdiction, current licensed standards, evidence dates, exceptions and independent testing.

- [ISO/IEC 27001:2022](https://www.iso.org/standard/27001) provides the information security management context. Confirm the example Annex A references against an authorized copy.
- [NIST Cybersecurity Framework](https://www.nist.gov/cyberframework) gives the CSF 2.0 vocabulary. The project uses category-level labels.
- [PCI DSS](https://www.pcisecuritystandards.org/standards/pci-dss/) gives context for card-data environments. The payment examples are internal checks only.
- [Excel Queries.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.queries.add) describes registering M queries with VBA.

## Limitations and future enhancements

This is a single-user educational model with 600 slots, one scenario and one evidence check per asset. It omits event dependencies, control implementation costs, loss uncertainty and tail losses. Filters on source worksheets do not change dashboard calculations. The historical cohort never expands. VBA logging is editable and misses direct cell changes. Sheet protection prevents accidental formula edits and has no password. Never store actual customer data or credentials here. For a larger project use durable IDs, role-based approvals, append-only logs, separate incident and control tables, versioned snapshots and loss distributions calibrated to reviewed data.

## Resume wording

Developed an Excel cybersecurity risk dashboard for 525 fictional banking assets and 6,300 assessments. Modelled residual risk and annual loss expectancy, reconciled dashboard outputs with Python and authored VBA, Power Query and PivotTable automation for remediation reviews and management reporting.

## Interview opening

“I wanted to see where severity rankings and dollar exposure disagree. A workstation scored 25 with $876 of annual exposure, while a database scored 4 with $879,840. I would review the database rating with its owner before making any spending decision.”
