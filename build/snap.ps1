param([string]$Xlsm, [string]$OutDir, [string]$Cases)
# Cases: "name|plane|L|B|D|holes|P|Dia;..." -> sets inputs, snapshots User sheet as PNG, prints status shapes
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($Xlsm)
  $u = $wb.Worksheets.Item('User')
  foreach ($c in $Cases.Split(';')) {
    $f = $c.Split('|')
    $u.Range('C3').Formula = $f[1]; $u.Range('C4').Formula = $f[2]; $u.Range('C5').Formula = $f[3]
    $u.Range('C6').Formula = $f[4]; $u.Range('C7').Formula = $f[5]; $u.Range('C8').Formula = $f[6]; $u.Range('C9').Formula = $f[7]
    $names = @(); foreach ($s in $u.Shapes) { if ($s.Name -like 'CFV_*') { $names += $s.Name } }
    "$($f[0]): shapes=" + ($names -join ',')
    $msg = $null; try { $msg = $u.Shapes.Item('CFV_Msg').TextFrame2.TextRange.Text } catch {}
    if ($msg) { "  MSG: $msg" }
    $rng = $u.Range('A1:M36')
    $rng.CopyPicture(1, 2)
    $ch = $u.ChartObjects().Add(0, 0, $rng.Width, $rng.Height)
    $ch.Activate() | Out-Null
    Start-Sleep -Milliseconds 300
    $ch.Chart.Paste()
    [void]$ch.Chart.Export((Join-Path $OutDir ($f[0] + '.png')))
    $ch.Delete()
  }
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
