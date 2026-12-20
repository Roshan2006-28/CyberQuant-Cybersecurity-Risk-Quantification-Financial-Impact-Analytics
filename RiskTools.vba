Option Explicit
Private Sub btnAssets_Click()
 Me.Hide
 ManageAssets
 Unload Me
End Sub
Private Sub btnCSV_Click()
 Me.Hide
 ImportCSV
 Unload Me
End Sub
Private Sub btnRefresh_Click()
 Me.Hide
 RefreshRisk
 Unload Me
End Sub
Private Sub btnDue_Click()
 Me.Hide
 ReviewDeadlines
 Unload Me
End Sub
Private Sub btnReport_Click()
 Me.Hide
 ManagementReport
 Unload Me
End Sub
