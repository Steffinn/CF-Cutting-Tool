param(
  [Parameter(Mandatory)] [string]$OutFile,      # full path of the .xlsm to create
  [Parameter(Mandatory)] [string]$BaseFolder,   # value for Settings!BaseFolder
  [string]$SourceExport = ""                    # folder to export modules to (optional)
)
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot 'src'
if (Test-Path -LiteralPath $OutFile) { throw "Refusing to overwrite $OutFile" }

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.EnableEvents = $false
try {
  $wb = $xl.Workbooks.Add()
  while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
  while ($wb.Worksheets.Count -gt 2) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $u = $wb.Worksheets.Item(1); $u.Name = 'User'
  $s = $wb.Worksheets.Item(2); $s.Name = 'Settings'

  function NameIt($nm, $rng) { [void]$wb.Names.Add($nm, $rng) }
  function SetV($cell, $val) { if ($val -is [int] -or $val -is [double]) { $cell.Formula = [string]$val } else { $cell.Formula = [string]$val } }

  # ---------------- Settings ----------------
  $s.Range('A1').Value2 = 'Settings - CF Cutting Tool'; $s.Range('A1').Font.Bold = $true; $s.Range('A1').Font.Size = 14
  $rows = @(
    @('Base folder', $BaseFolder, 'BaseFolder', 'Local path, not a web address'),
    @('Part folder (CATParts)', '01_CF 3D Part', 'PartFolder', 'Sub-folder of the base folder'),
    @('DXF folder (history)', '02_CF dxf', 'DxfFolder', 'Sub-folder of the base folder'),
    @('Record folder', '03_Excel Background Record', 'RecordFolder', 'Sub-folder of the base folder'),
    @('User folder (current DXF)', '04_User', 'UserFolder', 'Only the newest DXF made by the tool is kept here'),
    @('Record file name', 'Record on CF Cutting.xlsx', 'RecordFile', ''),
    @('Record sheet name', 'CF Records', 'RecordSheet', 'Created with headers if missing'),
    @('MinGap (mm)', 1, 'MinGap', 'Minimum material between hole and edge, and between holes')
  )
  $r = 3
  $s.Range('A2').Value2 = 'Setting'; $s.Range('B2').Value2 = 'Value'; $s.Range('C2').Value2 = 'Note'; $s.Range('A2:C2').Font.Bold = $true
  foreach ($row in $rows) {
    SetV $s.Cells.Item($r,1) $row[0]; SetV $s.Cells.Item($r,2) $row[1]; SetV $s.Cells.Item($r,3) $row[3]
    $s.Cells.Item($r,2).Interior.Color = 0xCCF2FF
    NameIt ('Set_' + $row[2]) $s.Cells.Item($r,2)
    $r++
  }
  $s.Columns.Item(1).ColumnWidth = 28; $s.Columns.Item(2).ColumnWidth = 80; $s.Columns.Item(3).ColumnWidth = 50

  # ---------------- User ----------------
  $u.Columns.Item(1).ColumnWidth = 2
  $u.Columns.Item(2).ColumnWidth = 30
  $u.Columns.Item(3).ColumnWidth = 44
  $u.Columns.Item(4).ColumnWidth = 3
  for ($c = 5; $c -le 13; $c++) { $u.Columns.Item($c).ColumnWidth = 9 }
  $u.Range('B1').Value2 = 'CF Plate Cutting Tool'; $u.Range('B1').Font.Bold = $true; $u.Range('B1').Font.Size = 16
  $inputs = @(
    @(3, 'Plane (DXF view)', 'XY', 'Plane'),
    @(4, 'Length (mm)', 200, 'Length'),
    @(5, 'Breadth (mm)', 100, 'Breadth'),
    @(6, 'Depth (mm)', 10, 'Depth'),
    @(7, 'Holes', 'Yes', 'Holes'),
    @(8, 'Hole position from edges (mm)', 10, 'HolePos'),
    @(9, 'Hole diameter (mm)', 10, 'HoleDia')
  )
  foreach ($i in $inputs) {
    SetV $u.Cells.Item($i[0],2) $i[1]
    $cell = $u.Cells.Item($i[0],3); SetV $cell $i[2]
    $cell.Interior.Color = 0xCCF2FF; $cell.HorizontalAlignment = -4131
    $cell.Borders.LineStyle = 1; $cell.Borders.Color = 0xA6A6A6
    NameIt ('In_' + $i[3]) $cell
  }
  NameIt 'CF_Inputs' $u.Range('C3:C9')
  $v = $u.Range('C3').Validation; $v.Delete(); $v.Add(3,1,1,'XY,YZ,ZX'); $v.ErrorMessage = 'Choose XY, YZ or ZX.'
  $v = $u.Range('C7').Validation; $v.Delete(); $v.Add(3,1,1,'Yes,No'); $v.ErrorMessage = 'Choose Yes or No.'
  $u.Range('B10').Value2 = 'XY = length x breadth with holes.  YZ = breadth x depth.  ZX = length x depth.'
  $u.Range('B10').Font.Italic = $true; $u.Range('B10').Font.Size = 9; $u.Range('B10').Font.Color = 0x595959

  # Button (rows 11-12)
  $top = $u.Range('B11').Top + 4; $left = $u.Range('B11').Left
  $btn = $u.Shapes.AddShape(5, $left, $top, 220, 34)
  $btn.Name = 'btnCreate'
  $btn.Fill.ForeColor.RGB = 0x7A3D1F
  $btn.Line.Visible = 0
  $btn.TextFrame2.TextRange.Text = 'Create part and DXF'
  $btn.TextFrame2.TextRange.Font.Size = 13; $btn.TextFrame2.TextRange.Font.Bold = 1
  $btn.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0xFFFFFF
  $btn.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
  $btn.TextFrame2.VerticalAnchor = 3
  $btn.Placement = 3
  $u.Rows.Item(11).RowHeight = 22; $u.Rows.Item(12).RowHeight = 22

  # Status area
  $u.Range('B14').Value2 = 'Status'; $u.Range('B14').Font.Bold = $true
  $st = $u.Range('B15:C19'); $st.Merge(); $st.WrapText = $true; $st.VerticalAlignment = -4160
  $st.Borders.LineStyle = 1; $st.Borders.Color = 0xA6A6A6; $st.Interior.Color = 0xF2F2F2
  $st.Value2 = 'Ready.'
  NameIt 'Out_Status' $u.Range('B15')
  $outs = @(@(21,'Last unique ID','Out_LastID'), @(22,'Part file','Out_PartFile'), @(23,'DXF file','Out_DxfFile'))
  foreach ($o in $outs) {
    $u.Cells.Item($o[0],2).Value2 = $o[1]; $u.Cells.Item($o[0],2).Font.Bold = $true
    $u.Cells.Item($o[0],3).Value2 = '-'
    $u.Cells.Item($o[0],3).NumberFormat = '@'
    NameIt $o[2] $u.Cells.Item($o[0],3)
  }

  # Drawing areas
  $a1 = $u.Range('E2:M18'); $a2 = $u.Range('E20:M36')
  foreach ($a in @($a1,$a2)) { $a.Interior.Color = 0xFFFFFF; $a.BorderAround(1, 2, 0, 0xBFBFBF) | Out-Null }
  NameIt 'Area_DXF' $a1
  NameIt 'Area_Ref' $a2
  $xl.ActiveWindow.DisplayGridlines = $false

  # ---------------- Code ----------------
  foreach ($m in 'CF_Input','CF_Draw','CF_Catia','CF_Dxf','CF_Files','CF_Record','CF_Main') {
    [void]$wb.VBProject.VBComponents.Import((Join-Path $src "$m.bas"))
  }
  $wb.VBProject.VBComponents.Item($u.CodeName).CodeModule.AddFromString((Get-Content -Raw (Join-Path $src 'Sheet_User.cls.txt')))
  $wb.VBProject.VBComponents.Item($s.CodeName).CodeModule.AddFromString((Get-Content -Raw (Join-Path $src 'Sheet_Settings.cls.txt')))
  $btn.OnAction = 'CF_Main.CreatePartAndDxf'

  $u.Activate(); $u.Range('C3').Select()
  $wb.SaveAs($OutFile, 52)
  $xl.EnableEvents = $true
  $xl.Run("'" + $wb.Name + "'!CF_Draw.Redraw")
  $wb.Save()

  if ($SourceExport) {
    if (-not (Test-Path -LiteralPath $SourceExport)) { New-Item -ItemType Directory -Path $SourceExport | Out-Null }
    foreach ($comp in $wb.VBProject.VBComponents) {
      $ext = switch ($comp.Type) { 1 {'.bas'} 2 {'.cls'} 3 {'.frm'} 100 {'.cls'} }
      if ($comp.Type -eq 100 -and $comp.CodeModule.CountOfLines -eq 0) { continue }
      $comp.Export((Join-Path $SourceExport ($comp.Name + $ext)))
    }
  }
  "Built $OutFile"
  $wb.Close($false)
}
finally {
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
