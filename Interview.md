# 25 technical interview questions and answers

1. **What decision does this dashboard support?** It helps a reviewer choose which assets need investigation by comparing severity, potential loss and missed deadlines.
2. **What is the grain of the register?** One current scenario per asset. The historical key is asset ID plus month within 2025.
3. **Why multiply likelihood and impact?** The product increases when either rating rises. It is a prioritization rule on ordinal inputs, so a score of 20 cannot be read as twice the probability of 10.
4. **How do inherent and residual risk differ?** Inherent risk describes exposure before controls. Residual risk applies the estimated effectiveness and rounds upward.
5. **Why round twice?** The inner rounding removes small floating-point differences before applying the integer ceiling. This prevents a computed value slightly above 10 from becoming 11 accidentally.
6. **How do thresholds differ from appetite?** Thresholds name severity bands. Appetite is the highest score management accepts. A reviewer can lower appetite without relabelling a band.
7. **Can 100% control effectiveness produce residual risk?** The score floor remains 1 by design. Estimated annual loss falls to zero under that extreme model assumption.
8. **What is SLE?** Multiply the asset value by the fraction lost in a single event. A $50,000 asset with 20% exposure has SLE of $10,000.
9. **What is ARO?** It is the average annual event count. An ARO of 0.5 represents one occurrence every two years on average.
10. **Why can ALE exceed asset value?** Recurring incidents may incur repeated recovery costs. Check whether repeated losses really apply before accepting the result.
11. **How do you avoid double-counting a control?** Apply the control once to event frequency for the financial estimate. Do not multiply the result by the residual score again.
12. **Why compare score and dollars separately?** Severity can reflect operational disruption while financial exposure depends on value, event frequency and loss fraction. A mismatch triggers a review.
13. **How does the heatmap work?** Each COUNTIFS expression matches the selected flag, one likelihood and one impact. The 25 counts must sum to the selected asset count.
14. **How do tied assets appear in the top ten?** A row-dependent fraction below one makes the priority unique without reversing two different integer scores. LARGE and MATCH locate the row.
15. **What happens when the filter matches nothing?** Counts are zero, the ranking is empty and averages show zero. Check the asset count before interpreting a zero rate.
16. **Why freeze historical observations?** Recalculating every historical month from current controls would erase the original assessment and bias the trend.
17. **What does Power Query add?** It promotes the register headers, removes empty slots, selects six fields and sets their types before loading CleanRisks.
18. **Why use one pivot cache?** Both views summarize the same cleaned rows. Shared cache membership lets the same slicers filter both views.
19. **How does the macro detect duplicates?** Locate compares trimmed IDs without case sensitivity. An edit must resolve to the row returned by the last search.
20. **What if the second imported row fails?** The importer restores the inventory snapshot and clears staged log entries before logging the rejection. This is a single-user rollback with no crash recovery.
21. **What counts as overdue?** The review date must exceed the due date and completion must be below 100%. The review date is fixed for reproducible demonstrations.
22. **How reliable is the audit trail?** It documents macro actions. Direct edits, mutable usernames and editable history prevent it from serving as independent evidence.
23. **Does an evidence pass prove compliance?** No. One sample cannot demonstrate complete scope, control design and operating effectiveness over time.
24. **How did you validate the project?** An independent Python script recalculates expected results from CSV and compares them with saved workbook values. Native Excel features need separate Windows acceptance tests.
25. **How would you prioritize investments?** Compare credible incremental ALE reductions with implementation and operating costs. Include regulatory obligations, service continuity, uncertainty and risk appetite before choosing a control.
