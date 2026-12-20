Attribute VB_Name = "Reporting"
Option Explicit
' Connect the query to an internal named range. No network source.
Public Sub BuildAnalytics()
 On Error GoTo failed
 Dim wb As Workbook, feed As Worksheet, view As Worksheet, lo As ListObject
 Dim pc As PivotCache, pt As PivotTable, other As PivotTable, sc As SlicerCache, k As Long
 Set wb = ThisWorkbook
 Application.CalculateFull
 wb.Names.Add Name:="RegisterFeed", RefersTo:="='Risk Register'!$A$3:$L$603"
 Set feed = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
 feed.Name = "Query Output"
 Set lo = feed.ListObjects.Add(SourceType:=xlSrcExternal, Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=RiskView;Extended Properties="""";", Destination:=feed.Range("A1"))
 lo.Name = "CleanRisks"
 With lo.QueryTable
  .CommandType = xlCmdSql
  .CommandText = "SELECT * FROM [RiskView]"
  .Refresh BackgroundQuery:=False
 End With
 Set view = wb.Worksheets.Add(After:=feed)
 view.Name = "Pivot Explorer"
 view.Range("A1") = "Current portfolio    /    Both pivot tables follow these slicers"
 view.Range("A1:J1").Interior.Color = RGB(16, 45, 76)
 view.Range("A1:J1").Font.Color = vbWhite
 Set pc = wb.PivotCaches.Create(xlDatabase, "CleanRisks", xlPivotTableVersion15)
 Set pt = pc.CreatePivotTable(view.Range("A17"), "ByDepartment")
 pt.PivotFields("Department").Orientation = xlRowField
 pt.PivotFields("Band").Orientation = xlColumnField
 pt.AddDataField pt.PivotFields("Asset"), "Asset count", xlCount
 Set other = pc.CreatePivotTable(view.Range("A32"), "ByClass")
 other.PivotFields("Class").Orientation = xlRowField
 other.AddDataField other.PivotFields("Residual"), "Mean score", xlAverage
 other.DataFields(1).NumberFormat = "0.00"
 view.Columns("A:J").ColumnWidth = 17
 For k = 0 To 2
  Set sc = wb.SlicerCaches.Add(pt, Choose(k + 1, "Department", "Class", "Band"))
  sc.PivotTables.AddPivotTable other
  sc.Slicers.Add view, , "Filter" & k, Choose(k + 1, "Department", "Class", "Band"), 32, 10 + 205 * k, 193, 188
 Next
 LogEvent "Setup", "", "Query and pivots built"
 wb.Sheets("Dashboard").Activate
 Exit Sub
failed:
 Err.Raise vbObjectError + 404, "BuildAnalytics", Err.Description
End Sub
Public Sub RefreshRisk()
 On Error GoTo failed
 Application.CalculateFull
 ThisWorkbook.Sheets("Query Output").ListObjects(1).QueryTable.Refresh BackgroundQuery:=False
 ThisWorkbook.Sheets("Pivot Explorer").PivotTables(1).PivotCache.Refresh
 LogEvent "Refresh", "", "Calculated and synchronized"
 MsgBox "Overdue in current dashboard selection: " & ThisWorkbook.Sheets("Dashboard").Range("M6").Value
 Exit Sub
failed:
 MsgBox "Refresh failed. " & Err.Description, vbExclamation
End Sub
Public Sub ReviewDeadlines()
 Application.Calculate
 ThisWorkbook.Sheets("Mitigation Tracker").Activate
 MsgBox "Overdue across all assets: " & Application.CountIf(ActiveSheet.Range("F4:F603"), "Overdue")
End Sub
Public Sub ManagementReport()
 On Error GoTo failed
 Dim tmp As Workbook, path As String, sh As Worksheet, n As Long
 Application.CalculateFull
 Set sh = ThisWorkbook.Sheets("Reports")
 path = ThisWorkbook.Path & Application.PathSeparator & "Management_" & Format(Now, "yyyymmdd_hhnnss")
 With sh.PageSetup
  .PrintArea = "$A$1:$H$19"
  .Orientation = xlLandscape
  .Zoom = False
  .FitToPagesWide = 1
  .FitToPagesTall = 1
 End With
 sh.ExportAsFixedFormat xlTypePDF, path & ".pdf"
 Set tmp = Workbooks.Add(xlWBATWorksheet)
 With tmp.Sheets(1)
  .Range("A1:B13").Value2 = sh.Range("A3:B15").Value2
  .Range("B6:B7").NumberFormat = "0.00%"
  .Range("B13").NumberFormat = "yyyy-mm-dd"
  .Columns("A:B").AutoFit
 End With
 tmp.SaveAs Filename:=path & ".csv", FileFormat:=xlCSVUTF8
 tmp.Close False
 Set tmp = Nothing
 LogEvent "Report", "", path
 MsgBox "PDF and CSV saved beside workbook"
 Exit Sub
failed:
 MsgBox "Report error. " & Err.Description, vbExclamation
 On Error Resume Next
 If Not tmp Is Nothing Then tmp.Close False
End Sub
Public Sub ShowTools()
 On Error GoTo failed
 Dim menuForm As Object
 Set menuForm = VBA.UserForms.Add("RiskTools")
 menuForm.Show
 Exit Sub
failed:
 MsgBox Err.Description
End Sub
