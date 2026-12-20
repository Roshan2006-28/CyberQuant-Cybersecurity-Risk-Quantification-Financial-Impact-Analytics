# Windows PowerShell 5.1. Run from the extracted folder with Excel closed.
$ErrorActionPreference='Stop'
$out=Join-Path $PSScriptRoot 'Northline.xlsm'
if(Test-Path $out){throw 'Move the existing Northline.xlsm to a backup folder first.'}
function New-RiskForm($name,$fields,$buttons){
 $component=$book.VBProject.VBComponents.Add(3)
 $component.Name=$name
 $component.Properties.Item('Caption').Value="Northline | $name"
 $component.Properties.Item('Width').Value=408
 $component.Properties.Item('Height').Value=90+24*$fields.Count+40*[Math]::Floor(($buttons.Count-1)/4)
 $ui=$component.Designer
 for($i=0;$i -lt $fields.Count;$i++){
  $label=$ui.Controls.Add('Forms.Label.1',"lbl$i",$true)
  $label.Caption=$fields[$i];$label.Left=12;$label.Top=14+24*$i;$label.Width=165
  $field=$ui.Controls.Add('Forms.TextBox.1',"f$i",$true)
  $field.Left=180;$field.Top=10+24*$i;$field.Width=193;$field.Height=19
 }
 for($i=0;$i -lt $buttons.Count;$i++){
  $b=$ui.Controls.Add('Forms.CommandButton.1',('btn'+$buttons[$i]),$true)
  $b.Caption=$buttons[$i];$b.Width=86;$b.Height=26;$b.Left=10+95*($i%4);$b.Top=18+24*$fields.Count+34*[Math]::Floor($i/4)
 }
 $component.CodeModule.AddFromString([IO.File]::ReadAllText("$PSScriptRoot\src\$name.vba"))
}
$excel=New-Object -ComObject Excel.Application
$excel.Visible=$true
try {
 $book=$excel.Workbooks.Open("$PSScriptRoot\Risk.xlsx")
 if(!$book.VBProject.VBComponents){throw 'Enable Excel VBA project object model access for installation.'}
 foreach($file in 'Assets','Reports'){[void]$book.VBProject.VBComponents.Import("$PSScriptRoot\src\$file.bas")}
 New-RiskForm 'AssetEditor' @('Asset ID','Class','Department','Owner','Asset value USD','Likelihood 1-5','Impact 1-5','Effectiveness 0-1','Exposure factor 0-1','Annual frequency','Due date serial','Progress 0-1','Evidence Pass or Gap') @('Find','Clear','Save','Delete')
 New-RiskForm 'RiskTools' @() @('Assets','CSV','Refresh','Due','Report')
 [void]$book.Queries.Add('RiskView',[IO.File]::ReadAllText("$PSScriptRoot\src\RiskView.pq"))
 $dash=$book.Worksheets.Item('Dashboard')
 $dash.Unprotect()
 $btn=$dash.Shapes.AddShape(5,$dash.Range('M3').Left,$dash.Range('M3').Top,165,22)
 $btn.TextFrame.Characters().Text='Open risk tools'
 $btn.OnAction='ShowTools'
 $dash.Protect('', $false, $true, $true)
 $book.SaveAs($out,52)
 $excel.Run("'Northline.xlsm'!BuildAnalytics")
 $book.Save()
 Write-Host "Built $out"
} finally {
 if($book){$book.Close($false)}
 $excel.Quit()
 [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
