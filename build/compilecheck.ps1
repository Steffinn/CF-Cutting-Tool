param([string]$Xlsm)
# Compiles each standard module line-by-line style: inserts module text into a fresh scratch module via CodeModule,
# then asks VBE to compile, watches for the error dialog with UIAutomation, dismisses it and reports the selection.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$xlPid = 0
$h = $xl.Hwnd
Add-Type -Namespace W -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
[void][W.U]::GetWindowThreadProcessId([IntPtr]$h, [ref]$xlPid)
"Excel pid $xlPid"
try {
  $wb = $xl.Workbooks.Open($Xlsm)
  $vbe = $xl.VBE
  # Run compile in a background runspace so this thread can watch the dialog
  $child = Join-Path $env:TEMP 'cf_compile_child.ps1'
  Set-Content -LiteralPath $child -Value ('$w=[Runtime.InteropServices.Marshal]::BindToMoniker("' + $Xlsm + '"); $w.Application.VBE.CommandBars.FindControl(1, 578).Execute()')
  $job = Start-Process powershell -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File',$child -PassThru -WindowStyle Hidden
  $found = $false
  for ($i = 0; $i -lt 30; $i++) {
    Start-Sleep -Milliseconds 500
    $root = [Windows.Automation.AutomationElement]::RootElement
    $cond = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty, [int]$xlPid)
    foreach ($w in $root.FindAll([Windows.Automation.TreeScope]::Children, $cond)) {
      $all = $w.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)
      foreach ($e in $all) { if ($e.Current.Name -like '*error*') { "DIALOG: " + $e.Current.Name; $found = $true } }
      if ($found) {
        foreach ($e in $all) { if ($e.Current.Name -eq 'OK') { try { $e.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke() } catch { "click: $_" } } }
      }
    }
    if ($found -or $job.HasExited) { break }
  }
  Start-Sleep 1
  "child exited: " + $job.HasExited
  $cp = $vbe.ActiveCodePane
  if ($cp) {
    $sl=0;$sc=0;$el=0;$ec=0
    $cp.GetSelection([ref]$sl,[ref]$sc,[ref]$el,[ref]$ec)
    "Module: " + $cp.CodeModule.Parent.Name + "  line $sl"
    "  >> " + $cp.CodeModule.Lines($sl, 1)
  }
  $wb.Close($false)
} finally { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); Stop-Process -Id $xlPid -Force -ErrorAction SilentlyContinue }
