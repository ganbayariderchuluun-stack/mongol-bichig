# Zuv bichgiin tovchiig jinkhene Word/Excel deer shalgana (COM).
#   powershell -ExecutionPolicy Bypass -File tools\spell-office-test.ps1
# Shaardlaga: suulgagchaar suulgasan baikh (dist\MongolBichig-Setup.exe /S).
# AUTOTEST-eer khorvuulsen MongolSpell.exe-g tur zuur solij (tsonkh delgetsnees gadna, focus avakhgui),
# test duusmagts uildverlesen exe-g butsaana. Zovkhon ooriin ekhluulsen WINWORD/EXCEL processiig khaana.
param([string]$Watch)
$ErrorActionPreference = 'Stop'
$U = New-Object Text.UTF8Encoding $false

function Get-PostMessage {
  $ab = [AppDomain]::CurrentDomain.DefineDynamicAssembly((New-Object Reflection.AssemblyName 'MBW'), 'Run')
  $tb = $ab.DefineDynamicModule('MBW').DefineType('MBU', 'Public,Class')
  [void]$tb.DefinePInvokeMethod('PostMessageW', 'user32.dll', 'Public,Static,PinvokeImpl', [Reflection.CallingConventions]::Standard, [bool], [Type[]]@([IntPtr], [int], [IntPtr], [IntPtr]), [Runtime.InteropServices.CallingConvention]::Winapi, [Runtime.InteropServices.CharSet]::Unicode)
  $tb.CreateType()
}

# --- Watcher mode: Excel-iin "Ctrl+Z ajillakhgui" MsgBox-iig OK darna (WM_COMMAND IDOK)
if ($Watch) {
  $before = $Watch -split ',' | Where-Object { $_ } | ForEach-Object { [int]$_ }
  [void][Reflection.Assembly]::LoadWithPartialName('UIAutomationClient')
  [void][Reflection.Assembly]::LoadWithPartialName('UIAutomationTypes')
  $A =[Windows.Automation.AutomationElement]; $T = [Windows.Automation.TreeScope]
  $pm = Get-PostMessage
  $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($sw.Elapsed.TotalSeconds -lt 90) {
    foreach ($np in @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id })) {
      $c = New-Object Windows.Automation.AndCondition((New-Object Windows.Automation.PropertyCondition($A::ProcessIdProperty, $np.Id)), (New-Object Windows.Automation.PropertyCondition($A::ClassNameProperty, '#32770')))
      $dlg = $A::RootElement.FindFirst($T::Children, $c)
      if ($dlg) {
        # Unicode MessageBoxW: kirill tekst "?" bish baikh yostoi
        $txt = ($dlg.FindAll($T::Descendants, [Windows.Automation.Condition]::TrueCondition) | ForEach-Object { $_.Current.Name }) -join ' '
        [void]$pm::PostMessageW([IntPtr]$dlg.Current.NativeWindowHandle, 0x111, [IntPtr]1, [IntPtr]0)
        if ($txt -match '\?\?\?') { exit 2 }
        exit 0
      }
    }
    Start-Sleep -Milliseconds 250
  }
  exit 1
}

$root = Split-Path -Parent $PSScriptRoot
$inst = "$env:LOCALAPPDATA\Programs\MongolBichig"
if (-not (Test-Path "$inst\MongolSpell.exe")) { throw "Not installed: run dist\MongolBichig-Setup.exe /S first" }
$d = [IO.File]::ReadAllText("$PSScriptRoot\spell-office-test.json", [Text.Encoding]::UTF8) | ConvertFrom-Json
$tmp = Join-Path $env:TEMP ('mbtest-' + [guid]::NewGuid().ToString('n').Substring(0, 8))
New-Item -ItemType Directory $tmp | Out-Null
$csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
& $csc /nologo /target:winexe /define:AUTOTEST /codepage:65001 "/out:$tmp\MongolSpell.exe" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Core.dll "$root\spell\MongolSpell.cs" "$root\dist\installer\SpellProduct.g.cs"
if ($LASTEXITCODE) { throw "csc failed" }
Copy-Item "$inst\MongolSpell.exe" "$tmp\MongolSpell.prod.exe"
Copy-Item "$tmp\MongolSpell.exe" "$inst\MongolSpell.exe" -Force
$auto = Join-Path $env:TEMP 'mb-spell-autotest'
[IO.File]::WriteAllText("$auto.txt", $d.actions, $U)
$fail = 0
$beforeW = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$beforeX = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
try {
  # ---------------- Word
  $w = New-Object -ComObject Word.Application
  try {
    [void]$w.AddIns.Add("$env:APPDATA\Microsoft\Word\STARTUP\MongolBichig.dotm", $true)
    $doc = $w.Documents.Add()
    $doc.Content.Text = $d.word
    $w.Run('MongolZuvBichig')
    $after = $doc.Content.Text
    [void]$doc.Undo(1)
    $undone = $doc.Content.Text
    $doc.Close([ref]0)
  } finally { $w.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }
  Write-Host ("Word dialog log:`n" + [IO.File]::ReadAllText("$auto.log", [Text.Encoding]::UTF8))
  Copy-Item "$auto.png" "$tmp\dialog-word.png"
  if ($after -ceq $d.wordExpect) { Write-Host 'OK   Word: zasvar' } else { $fail++; Write-Host "FAIL Word: $after" }
  if ($undone -ceq ($d.word + "`r")) { Write-Host 'OK   Word: Ctrl+Z neg alkhamaar butsana' } else { $fail++; Write-Host "FAIL Word undo: $undone" }

  # ---------------- Excel
  $watcher = Start-Process powershell -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath, '-Watch', (($beforeX -join ',') + ',') -WindowStyle Hidden -PassThru
  $x = New-Object -ComObject Excel.Application
  try {
    $x.DisplayAlerts = $false
    [void]$x.Workbooks.Open("$env:APPDATA\Microsoft\AddIns\MongolBichig.xlam")
    $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
    for ($i = 0; $i -lt $d.excel.Count; $i++) { $ws.Cells.Item($i + 1, 1).Value2 = $d.excel[$i] }
    $ws.Cells.Item(4, 1).Formula = '=MONGOL(A1)'
    [void]$ws.Range('A1').Select()
    $x.Run('MongolBichig.xlam!MongolZuvBichig')
    $res = @(); for ($i = 1; $i -le 4; $i++) { $res += [string]$ws.Cells.Item($i, 1).Formula }
    $wb.Close($false)
  } finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
  Write-Host ("Excel dialog log:`n" + [IO.File]::ReadAllText("$auto.log", [Text.Encoding]::UTF8))
  Copy-Item "$auto.png" "$tmp\dialog-excel.png"
  for ($i = 0; $i -lt 4; $i++) {
    if ($res[$i] -ceq $d.excelExpect[$i]) { Write-Host "OK   Excel A$($i+1): $($res[$i])" } else { $fail++; Write-Host "FAIL Excel A$($i+1): $($res[$i])" }
  }
  if (-not $watcher.WaitForExit(5000)) { $watcher.Kill(); $fail++; Write-Host 'FAIL Excel: MsgBox not seen' }
  elseif ($watcher.ExitCode -eq 2) { $fail++; Write-Host 'FAIL Excel: MsgBox text shows ??? (not Unicode)' }
  elseif ($watcher.ExitCode -ne 0) { $fail++; Write-Host 'FAIL Excel: MsgBox not seen' }
  else { Write-Host 'OK   Excel: Unicode MsgBox' }
} finally {
  Copy-Item "$tmp\MongolSpell.prod.exe" "$inst\MongolSpell.exe" -Force
  Remove-Item "$auto.txt", "$auto.log", "$auto.png" -ErrorAction SilentlyContinue
  Start-Sleep -Milliseconds 800
  Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $beforeW -notcontains $_.Id } | Stop-Process -Force
  Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $beforeX -notcontains $_.Id } | Stop-Process -Force
  Get-Process MongolSpell -ErrorAction SilentlyContinue | Stop-Process -Force
}
Write-Host "Screenshots: $tmp"
if ($fail) { Write-Host "FAILED: $fail"; exit 1 } else { Write-Host 'ALL OK' }
