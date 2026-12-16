param(
  [Parameter(Mandatory)] [string]$Base,        # TEST copy of the folder structure (never the real one)
  [string]$SampleDxf = ''                       # optional: any unrelated DXF, copied into 04_User for test 9
)
$ErrorActionPreference = 'Stop'
$proof = Join-Path $PSScriptRoot 'proof'
$xlsm = Join-Path $Base '04_User\CF Cutting Tool.xlsm'
$u4 = Join-Path $Base '04_User'

function Catia-Docs { (cscript //nologo (Join-Path $proof 'probe.vbs')) -join "`n" }
function List($sub) { (Get-ChildItem -LiteralPath (Join-Path $Base $sub) -File | % Name | Sort-Object) -join ', ' }

# Test 9 setup: unrelated files in 04_User
if ($SampleDxf) { Copy-Item -LiteralPath $SampleDxf (Join-Path $u4 'CF 10 Cutting 200x100x10 mm.dxf') } else { Set-Content -LiteralPath (Join-Path $u4 'CF 10 Cutting 200x100x10 mm.dxf') -Value '0' }
Set-Content -LiteralPath (Join-Path $u4 'notes.txt') -Value 'keep me'
Set-Content -LiteralPath (Join-Path $u4 'other drawing.dxf') -Value '0'
Set-Content -LiteralPath (Join-Path $u4 'CF_10_Cutting_200x100x10_mm.dxf') -Value '0'
$before9 = Get-ChildItem -LiteralPath $u4 -File | ? { $_.Name -ne 'CF Cutting Tool.xlsm' } | % { "$($_.Name)|$($_.Length)|$($_.LastWriteTime.Ticks)" }

"CATIA before: " + (Catia-Docs)

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {
  $wb = $xl.Workbooks.Open($xlsm)
  $u = $wb.Worksheets.Item('User')
  function Job($plane, $L, $B, $D, $holes, $P, $Dia) {
    Start-Sleep -Milliseconds 1300
    $u.Range('C3').Formula = $plane; $u.Range('C4').Formula = "$L"; $u.Range('C5').Formula = "$B"; $u.Range('C6').Formula = "$D"
    $u.Range('C7').Formula = $holes; $u.Range('C8').Formula = "$P"; $u.Range('C9').Formula = "$Dia"
    $xl.Run("'" + $wb.Name + "'!CF_Main.RunJobForTest")
  }
  "---- Test 5 (L=10, P=10)"; Job 'XY' 10 100 10 'Yes' 10 10
  "---- Test 6 (P=5, D=10)";  Job 'XY' 200 100 10 'Yes' 5 10
  "  01: " + (List '01_CF 3D Part'); "  02: " + (List '02_CF dxf')
  foreach ($t in @(@('1','XY',200,100,10,'Yes',10,10), @('2','YZ',200,100,10,'Yes',10,10), @('3','ZX',200,100,10,'Yes',10,10), @('4','XY',200,100,10,'No',10,10), @('11','XY',200,100,2.5,'Yes',10,10))) {
    "---- Test $($t[0]) ($($t[1]) $($t[2])x$($t[3])x$($t[4]) holes=$($t[5]))"
    $r = Job $t[1] $t[2] $t[3] $t[4] $t[5] $t[6] $t[7]
    "  result: $r"
    "  status: " + $u.Range('B15').Text
    "  04_User: " + (List '04_User')
    $dxf = Get-ChildItem -LiteralPath (Join-Path $Base '02_CF dxf') -Filter *.dxf | Sort-Object LastWriteTime | Select-Object -Last 1
    "  DXF entities (" + $dxf.Name + "):"
    cscript //nologo (Join-Path $proof 'dxfcheck.vbs') $dxf.FullName | % { "     $_" }
  }
  "  01: " + (List '01_CF 3D Part'); "  02: " + (List '02_CF dxf')

  "---- Test 8 (record locked by another Excel)"
  $xl2 = New-Object -ComObject Excel.Application; $xl2.Visible = $false; $xl2.DisplayAlerts = $false
  $lockWb = $xl2.Workbooks.Open((Join-Path $Base '03_Excel Background Record\Record on CF Cutting.xlsx'))
  "  locker read-only? " + $lockWb.ReadOnly
  $n01 = (Get-ChildItem -LiteralPath (Join-Path $Base '01_CF 3D Part')).Count; $n02 = (Get-ChildItem -LiteralPath (Join-Path $Base '02_CF dxf')).Count
  $u4before = List '04_User'
  "  result: " + (Job 'XY' 300 150 6 'Yes' 12 8)
  "  files in 01/02 before/after: $n01/$n02 -> " + (Get-ChildItem -LiteralPath (Join-Path $Base '01_CF 3D Part')).Count + "/" + (Get-ChildItem -LiteralPath (Join-Path $Base '02_CF dxf')).Count
  "  04_User unchanged: " + ($u4before -eq (List '04_User'))
  $lockWb.Close($false); $xl2.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl2)

  "---- Test 9 (unrelated files untouched)"
  $after9 = Get-ChildItem -LiteralPath $u4 -File | % { "$($_.Name)|$($_.Length)|$($_.LastWriteTime.Ticks)" }
  foreach ($x in $before9) { "  " + ($x.Split('|')[0]) + " kept unchanged: " + ($after9 -contains $x) }

  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
"---- Test 10: CATIA after: " + (Catia-Docs)

