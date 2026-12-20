Option Explicit
Private current As Long
Private Sub btnFind_Click()
 Dim i As Long
 On Error GoTo failed
 If Len(Trim$(Me.f0.Text)) = 0 Then Exit Sub
 current = Locate(Me.f0.Text)
 If current = 0 Then
  MsgBox "ID not found"
  Exit Sub
 End If
 For i = 0 To 12
  Me.Controls("f" & i).Value = Inventory.Cells(current, i + 1).Value2
 Next
 Exit Sub
failed:
 MsgBox Err.Description
End Sub
Private Sub btnClear_Click()
 Dim i As Long
 current = 0
 For i = 0 To 12
  Me.Controls("f" & i).Value = ""
 Next
End Sub
Private Sub btnSave_Click()
 On Error GoTo failed
 Dim fields(0 To 12) As Variant, i As Long
 For i = 0 To 12
  fields(i) = Me.Controls("f" & i).Value
 Next
 SaveRecord fields, current
 btnClear_Click
 MsgBox "Saved. Use RefreshRisk for pivot views."
 Exit Sub
failed:
 MsgBox Err.Description, vbExclamation
End Sub
Private Sub btnDelete_Click()
 On Error GoTo failed
 If current = 0 Or Len(Me.f0.Text) = 0 Then Exit Sub
 If Locate(Me.f0.Text) <> current Then Exit Sub
 If MsgBox("Delete " & Me.f0.Text & " from current inventory?", vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
 Inventory.Cells(current, 1).Resize(1, 13).ClearContents
 LogEvent "Delete", Me.f0.Text, "Row " & current
 Application.Calculate
 btnClear_Click
 Exit Sub
failed:
 MsgBox Err.Description
End Sub
