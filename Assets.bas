Attribute VB_Name = "Assets"
Option Explicit
' All record writes use the same fixed input range. Never delete entire rows.
Public Function Inventory() As Worksheet
 Set Inventory = ThisWorkbook.Sheets("Asset Inventory")
End Function
Public Sub LogEvent(ByVal action As String, ByVal key As String, ByVal detail As String)
 Dim n As Long
 With ThisWorkbook.Sheets("Audit Log")
  n = .Cells(.Rows.Count, 1).End(xlUp).Row + 1
  .Cells(n, 1) = Now
  .Cells(n, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
  .Cells(n, 2) = "'" & Application.UserName
  .Cells(n, 3) = action
  .Cells(n, 4) = "'" & key
  .Cells(n, 5) = "'" & detail
 End With
End Sub
Public Function Locate(ByVal key As String) As Long
 Dim c As Range
 For Each c In Inventory.Range("A4:A603")
  If StrComp(Trim$(CStr(c.Value2)), Trim$(key), vbTextCompare) = 0 Then
   Locate = c.Row
   Exit Function
  End If
 Next
End Function
Private Sub Require(ByVal ok As Boolean, ByVal why As String)
 If Not ok Then Err.Raise vbObjectError + 122, "Inventory", why
End Sub
Private Function InList(ByVal item As String, ByVal choices As String) As Boolean
 InList = InStr(1, "|" & choices & "|", "|" & item & "|", vbBinaryCompare) > 0
End Function
Public Sub SaveRecord(ByVal fields As Variant, ByVal editing As Long)
 Dim i As Long, n As Long, x As Double, data(1 To 1, 1 To 13) As Variant, t As String
 Require UBound(fields) = 12, "Expected 13 columns"
 For i = 0 To 12
  t = Trim$(CStr(fields(i)))
  Require Len(t) > 0 And Len(t) <= 60, "Missing or long field " & (i + 1)
  Require InStr(t, "|") = 0 And InStr(t, ",") = 0 And InStr("=+-@'", Left$(t, 1)) = 0, "Invalid text in field " & (i + 1)
  If i >= 4 And i <= 11 Then
   Require IsNumeric(t), "Number required in field " & (i + 1)
   x = CDbl(t)
   Select Case i
    Case 4: Require x >= 1 And x <= 1000000000#, "Check USD value"
    Case 5, 6: Require x >= 1 And x <= 5 And x = Fix(x), "Rating must be 1 to 5"
    Case 9: Require x >= 0 And x <= 100, "ARO must be 0 to 100"
    Case 10: Require x >= 36526 And x <= 73050 And x = Fix(x), "Use a date serial from 36526 to 73050"
    Case Else: Require x >= 0 And x <= 1, "Enter fractions from 0 to 1"
   End Select
   data(1, i + 1) = x
  Else
   data(1, i + 1) = t
  End If
 Next
 Require Not (data(1, 1) Like "*[!A-Za-z0-9_-]*") And data(1, 1) Like "[A-Za-z]*", "Start ID with a letter. Use letters, digits, underscore or dash."
 Require InList(data(1, 2), "ATM|Bank server|Customer database|Firewall|Cloud instance|Payment gateway|Workstation"), "Unknown class"
 Require InList(data(1, 3), "Retail|Treasury|Payments|Technology|Operations|Corporate"), "Unknown department"
 Require InList(data(1, 13), "Pass|Gap"), "Use Pass or Gap"
 n = Locate(data(1, 1))
 If editing > 0 Then
  Require n = editing, "Search again before editing. IDs cannot change."
 Else
  Require n = 0, "Duplicate ID " & data(1, 1)
  n = Locate("")
  Require n > 0, "All 600 slots in use"
 End If
 Inventory.Cells(n, 1).Resize(1, 13).Value2 = data
 LogEvent IIf(editing > 0, "Edit", "Add"), CStr(data(1, 1)), "Inventory row " & n
 Application.Calculate
End Sub
Public Sub ManageAssets()
 On Error GoTo failed
 Dim editor As Object
 Set editor = VBA.UserForms.Add("AssetEditor")
 editor.Show
 Exit Sub
failed:
 MsgBox Err.Description, vbExclamation
End Sub
Public Sub ImportCSV()
 ' Plain comma-separated input only. Restore the entire batch on failure.
 Dim f As Variant, h As Integer, lineText As String, snapshot As Variant, firstLog As Long, cnt As Long, why As String
 On Error GoTo failed
 f = Application.GetOpenFilename("CSV (*.csv),*.csv")
 If VarType(f) = vbBoolean Then Exit Sub
 snapshot = Inventory.Range("A4:M603").Value2
 With ThisWorkbook.Sheets("Audit Log")
  firstLog = .Cells(.Rows.Count, 1).End(xlUp).Row + 1
 End With
 h = FreeFile
 Open CStr(f) For Input As #h
 Line Input #h, lineText
 Require lineText = "AssetID,Class,Department,Owner,ValueUSD,Likelihood,Impact,Effectiveness,Exposure,ARO,DueSerial,Progress,Evidence", "Use the sample header"
 Do Until EOF(h)
  Line Input #h, lineText
  If Len(Trim$(lineText)) > 0 Then
   SaveRecord Split(lineText, ","), 0
   cnt = cnt + 1
  End If
 Loop
 Close #h
 h = 0
 LogEvent "CSV import", "", CStr(cnt) & " rows"
 MsgBox cnt & " added. Run RefreshRisk to update pivots."
 Exit Sub
failed:
 why = Err.Description
 On Error Resume Next
 If h > 0 Then Close #h
 If firstLog > 0 Then
  Inventory.Range("A4:M603").Value2 = snapshot
  ThisWorkbook.Sheets("Audit Log").Cells(firstLog, 1).Resize(601, 5).ClearContents
  LogEvent "Import rejected", "", why
 End If
 MsgBox why, vbExclamation
End Sub
