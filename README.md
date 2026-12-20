# Cybersecurity Risk Assessment and Financial Impact Dashboard for Banking Enterprises

Northline is a fictional enterprise. This independent JPMorgan Chase FinTech and Banking placement portfolio exercise uses no bank systems, customer data, employer branding or internal procedures. All results describe generated data. Monetary amounts are USD.

## Start here

1. Extract the whole ZIP into a writable local folder. Keep src beside Risk.xlsx. Open Risk.xlsx in desktop Excel. The dashboard, formula sheets, three charts and dropdown filters work independently of the add-on code. Choose Automatic calculation and press Ctrl+Alt+F9 to recalculate. Start with both filters on All.
2. Read Guide.md for the architecture, scoring and assumptions. Use Briefing.pptx for the walkthrough and Interview.md to practise. Check Tests.md before demonstrating.
3. Keep a pristine copy. The initial review date is 31 December 2025. Change Settings B8 to simulate a different review date. Dates do not roll forward by themselves.
4. Choose Payments in Dashboard C3 and Workstation in I3. Find NL0137 in Asset Inventory using Ctrl+F. Trace the same row across Risk Register and Financial Impact Analysis. Return both filters to All when finished.

## Build Northline.xlsm on Windows

The distribution contains an XLSX and a local builder. No binary macro project is preinstalled. Use desktop Excel for Microsoft 365 on Windows with Power Query, VBA and Microsoft Forms installed. Target an English locale with a decimal point. Excel Online cannot run this installer. PowerShell and Excel must be allowed by your device policy.

1. Review Install.ps1 and src first. Close Excel and save other work. Use only a trusted local copy. Do not lower global macro security or bypass organizational restrictions.
2. If permitted, in Excel choose File → Options → Trust Center → Trust Center Settings → Macro Settings. Record your current setting for “Trust access to the VBA project object model”. The builder needs that permission temporarily to create the two UserForms. Enable it only for installation, then close Excel. If unavailable, use Risk.xlsx or the manual route below.
3. Open Windows PowerShell in the extracted folder containing Install.ps1. Run:

       .\Install.ps1

4. The script opens the XLSX in Excel, imports both BAS modules, creates both UserForms, registers RiskView, saves Northline.xlsm and calls BuildAnalytics. Wait for “Built” and Excel to close. Restore the VBA project access setting immediately, including after a failure. Open Northline.xlsm and allow the reviewed macros only if your environment permits them. The script refuses to overwrite an existing XLSM.
5. In the VBA editor (Alt+F11), use Debug → Compile VBAProject. Verify Query Output and Pivot Explorer exist. If Excel blocked the installation macro after SaveAs, open the saved XLSM, check that neither extra sheet exists, then use Alt+F8 → BuildAnalytics once and save. Never run it again on a completed workbook. If setup partially completed, keep a backup and rebuild from Risk.xlsx. There are no external data credentials.
6. Choose Open risk tools or Alt+F8 → ShowTools. Assets opens the editor. Enter only the ID and click Find before an edit or deletion. Clear resets the form for an addition. Enter all 13 fields, then Save. Delete asks for confirmation. CSV accepts data/new_asset.csv. Refresh updates the query and shared pivot cache. Due opens the action tracker. Report exports two timestamped files alongside the workbook. Save the workbook to persist changes.

## Manual setup without programmatic VBA access

1. Save a copy of Risk.xlsx as Northline.xlsm. In Alt+F11 → File → Import File, import src/Assets.bas and src/Reports.bas. Do not paste the Attribute lines into a code window.
2. Insert → UserForm. In Properties set (Name) to AssetEditor, Width 408, Height 402. Add 13 text boxes named f0 through f12 in data/assets.csv header order. Label them with the corresponding field names. Add four CommandButtons named btnFind, btnClear, btnSave, btnDelete and caption each with its action. Right-click the form → View Code and paste all of src/AssetEditor.vba into the empty code window.
3. Insert another form named RiskTools. Add CommandButtons btnAssets, btnCSV, btnRefresh, btnDue and btnReport. Set captions to the action after btn. Paste src/RiskTools.vba into that form's empty code window. Compile and save. The installer contains exact control positions if desired. Use Alt+F8 → ShowTools to launch without a shape.
4. In the VBA Immediate window (Ctrl+G) run this single statement to register the M query without loading it prematurely. Keep the extracted src folder next to the XLSM.

       ActiveWorkbook.Queries.Add "RiskView", CreateObject("Scripting.FileSystemObject").OpenTextFile(ActiveWorkbook.Path & "\src\RiskView.pq", 1).ReadAll

5. In Excel press Alt+F8 → BuildAnalytics → Run once. Save and test. The macro names the register feed, loads the query to a local table, creates two PivotTables and connects three slicers. The slicers affect Pivot Explorer only. Dashboard dropdowns control the formula dashboard and Reports.
6. If you need portable .frm/.frx files, right-click each created form in Project Explorer → Export File. Keep any matching .frx with its .frm. The original form source is distributed as event code and a designer script.

## Rebuild the base files (optional for developers)

The finished workbook does not need Python or Node. For reproducibility the source folder contains the seeded data generator and workbook builder build.mjs, OOXML finishing script finish.py, test.py and slide builder deck.mjs. On a development copy with Node.js and @oai/artifact-tool available, plus Python 3 and lxml, run these from the project root in order. The JS dependency is environment-specific and is not bundled.

    node src/build.mjs
    python src/finish.py
    python src/test.py
    node src/deck.mjs

The first two steps overwrite generated files. The read-only test alone uses Python's standard library. The sample history CSV is an archival dataset. ImportCSV accepts only the inventory schema. Do not reimport the already loaded assets.csv.
