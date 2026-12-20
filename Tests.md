# Acceptance checklist

## Completed checks

Run python src/test.py from the extracted folder on an untouched copy. See Verification.txt for the recorded output. The script checks XML readability, CSV keys, December reconciliation and independently derives expected values for cached workbook results. The checks do not execute formulas in Excel or certify visual rendering.

## Pending desktop Excel tests

Use disposable copies and reset each scenario. These expected results are test targets. The builder, native UserForms, VBA, Power Query, PivotTables, slicers, Excel recalculation, chart rendering, print layout and exports have not been exercised in desktop Excel.

| Scenario | Action | Expected result |
|---|---|---|
| Initial load | Recalculate with All and All | 525 assets, 21 critical, 206 overdue, 53 above appetite, 81.9% pass, 51.7% mean progress. Net ALE $42,192,954.70 before display rounding. |
| Financial check | Subtract residual from gross | $69,708,915.40 less $42,192,954.70 gives $27,515,960.70. |
| Heatmap | Sum the 25 numbers after each filter change | Equals the selected total. The underlying dimensions are inherent. |
| Bands | Use a 5 by 5 test record and effectiveness 80%, 76%, 60%, 56%, 40%, 36% | Scores 5, 6, 10, 11, 15, 16. Bands Low, Medium, Medium, High, High, Critical. |
| Custom settings | Raise B6 to 16 with a score of 16 | That score becomes High. Setting B6 equal to B5 is rejected. |
| Appetite | Set B7 to 9 | A score of 10 is now Above even though it remains Medium. |
| Input rejection | Enter 6 for likelihood or 1.1 for effectiveness | Editor rejects the write. |
| Protection | Type over Risk Register F4 | Excel refuses the edit. Dashboard dropdowns remain available. |
| Installation | Run the installer on a clean folder and compile | Two new sheets, two modules and two forms. CleanRisks has 525 data rows. |
| CSV success | Import new_asset.csv on fresh data | 526 assets, 22 critical, 207 overdue and $16,000 higher net ALE. |
| Duplicate | Import the sample twice | Second import rejected, no additional asset. |
| Rollback | In a fresh copy duplicate the sample line within one CSV and import | 525 assets remain. Log records the rejected batch. |
| Search and update | Find NL0137, set effectiveness to 0.4 and save | Score 15, net ALE $525.60 and Edit logged. December history stays at 25. |
| Deletion | Find DEMO01 after adding it. Cancel then confirm deletion | Cancel preserves it. Confirm clears one slot, keeps formulas and records Delete. |
| Deadlines | Set due date to the review date, then one day earlier | Open becomes Overdue at progress below 1. At 1 the row is Closed. |
| Pivot refresh | Refresh and select Technology with other slicers clear | Both pivots filter. Initially High plus Critical equals 13. Dashboard filters remain independent. |
| Report | Return to All, run ManagementReport | Timestamped PDF and CSV beside XLSM. Compare eight results and date with Reports. |
| Error handling | Try saving reports in a read-only location | VBA shows the error. Verify output files before retrying. |

If Power Query fails, check Excel's Data → Queries & Connections for RiskView and verify the workbook name RegisterFeed points to A3:L603 of Risk Register. A missing Mashup provider requires a supported Excel installation. A blocked macro or PowerShell policy should be referred to the device administrator. Continue with the XLSX on restricted machines.
