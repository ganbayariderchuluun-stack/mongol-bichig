# Zuv bichgiin tovchiig jinkhene Word/Excel deer shalgana (COM).
#   powershell -ExecutionPolicy Bypass -File tools\spell-office-test.ps1
# Shaardlaga: suulgagchaar suulgasan baikh (dist\MongolBichig-Setup.exe /S) - MongolSpell.exe, toli.
# .dotm/.xlam-iig dist\office-oos (build.ps1-iin shine ur dun) achaalna; Word-d suulgasan khuuchin nemeltiig
# zovkhon ene test-iin Word dotor untraana.
# AUTOTEST-eer khorvuulsen MongolSpell.exe-g tur zuur solij (tsonkh delgetsnees gadna, focus avakhgui),
# test duusmagts uildverlesen exe-g butsaana. Zovkhon ooriin ekhluulsen WINWORD/EXCEL processiig khaana.
# "Avtomat zasvart nemekh" (learn) zamyg shalgaad, nemsen khosuudyg khasch, log-iig butsaana.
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
& $csc /nologo /target:winexe /define:AUTOTEST /codepage:65001 "/out:$tmp\MongolSpell.exe" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Core.dll /r:Microsoft.CSharp.dll /r:System.Web.Extensions.dll "$root\spell\MongolSpell.cs" "$root\spell\License.cs" "$root\spell\Update.cs" "$root\spell\Review.cs" "$root\dist\installer\SpellProduct.g.cs"
if ($LASTEXITCODE) { throw "csc failed" }
Copy-Item "$inst\MongolSpell.exe" "$tmp\MongolSpell.prod.exe"
Copy-Item "$tmp\MongolSpell.exe" "$inst\MongolSpell.exe" -Force
$auto = Join-Path $env:TEMP 'mb-spell-autotest'
[IO.File]::WriteAllText("$auto.txt", $d.actions, $U)
Copy-Item "$root\dist\office\MongolBichig.dotm", "$root\dist\office\MongolBichig.xlam" $tmp
$acw = "$env:APPDATA\MongolBichig\autocorrect-word.txt"; $acx = "$env:APPDATA\MongolBichig\autocorrect-excel.txt"
function Get-Bytes($p) { if (Test-Path $p) { , [IO.File]::ReadAllBytes($p) } else { $null } }
function Set-Bytes($p, $b) { if ($null -eq $b) { Remove-Item $p -ErrorAction SilentlyContinue } else { [IO.File]::WriteAllBytes($p, $b) } }
function Read-Pairs($p) {
  $h = New-Object 'Collections.Generic.Dictionary[string,string]' ([StringComparer]::Ordinal)
  if (Test-Path $p) { foreach ($l in [IO.File]::ReadAllLines($p, [Text.Encoding]::UTF8)) { $q = $l.Split("`t"); if ($q.Count -ge 2) { $h[$q[0]] = $q[1] } } }
  , $h
}
# Shineer surasan khosuud: log-d nemegdsen moruud
function Get-Learned($p, $old) { $n = Read-Pairs $p; @($n.Keys | Where-Object { -not ($old.ContainsKey($_) -and $old[$_] -ceq $n[$_]) } | ForEach-Object { "$_`t" + $n[$_] }) }
function Test-Learned($name, $learned, $inList) {
  foreach ($e in $d.learnExpect) {
    if ($learned -ccontains $e) { Write-Host "OK   ${name}: log-d surav $($e.Replace("`t", ' -> '))" } else { $script:fail++; Write-Host "FAIL ${name}: log-d alga $($e.Replace("`t", ' -> '))" }
  }
  foreach ($e in $learned) { if ($inList[$e]) { Write-Host "OK   ${name}: AutoCorrect-d bga $($e.Replace("`t", ' -> '))" } else { $script:fail++; Write-Host "FAIL ${name}: AutoCorrect-d alga $($e.Replace("`t", ' -> '))" } }
}
$logW = Get-Bytes $acw; $logX = Get-Bytes $acx
$oldW = Read-Pairs $acw; $oldX = Read-Pairs $acx
$fail = 0
$beforeW = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$beforeX = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
try {
  # ---------------- Word
  $w = New-Object -ComObject Word.Application
  try {
    foreach ($a in @($w.AddIns)) { if ($a.Name -like 'MongolBichig*') { $a.Installed = $false } }
    [void]$w.AddIns.Add("$tmp\MongolBichig.dotm", $true)
    $doc = $w.Documents.Add()
    $doc.Content.Text = $d.word
    $w.Run('MongolZuvBichig')
    $after = $doc.Content.Text
    [void]$doc.Undo(1)
    $undone = $doc.Content.Text
    $doc.Close([ref]0)
    # Surasan khosuud Word-iin mongol (1104) AutoCorrect jagsaaltad bga eskh; shalgaad khasna
    $learnW = Get-Learned $acw $oldW; $inW = @{}
    $m = [Type]::Missing; $t = $w.Documents.Add($m, $m, $m, $false); $t.Range().Text = ' '; $t.Range().LanguageID = 1104; $t.Range().Select()
    foreach ($e in $learnW) { $q = $e.Split("`t"); try { $it = $w.AutoCorrect.Entries.Item($q[0]); $inW[$e] = ($it.Value -ceq $q[1]); $it.Delete() } catch { $inW[$e] = $false } }
    if ($learnW.Count) { [void]$w.Dialogs.Item(378).Execute() }   # khasaltyg MSO1104.acl-d shuud khadgalna
    $t.Close([ref]0)
  } finally { $w.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }
  Test-Learned 'Word' $learnW $inW
  Write-Host ("Word dialog log:`n" + [IO.File]::ReadAllText("$auto.log", [Text.Encoding]::UTF8))
  Copy-Item "$auto.png" "$tmp\dialog-word.png"
  if ($after -ceq $d.wordExpect) { Write-Host 'OK   Word: zasvar' } else { $fail++; Write-Host "FAIL Word: $after" }
  if ($undone -ceq ($d.word + "`r")) { Write-Host 'OK   Word: Ctrl+Z neg alkhamaar butsana' } else { $fail++; Write-Host "FAIL Word undo: $undone" }

  # ---------------- Excel
  $watcher = Start-Process powershell -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath, '-Watch', (($beforeX -join ',') + ',') -WindowStyle Hidden -PassThru
  $x = New-Object -ComObject Excel.Application
  try {
    $x.DisplayAlerts = $false
    [void]$x.Workbooks.Open("$tmp\MongolBichig.xlam")
    $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
    for ($i = 0; $i -lt $d.excel.Count; $i++) { $ws.Cells.Item($i + 1, 1).Value2 = $d.excel[$i] }
    $ws.Cells.Item(4, 1).Formula = '=MONGOL(A1)'
    [void]$ws.Range('A1').Select()
    $x.Run('MongolBichig.xlam!MongolZuvBichig')
    $res = @(); for ($i = 1; $i -le 4; $i++) { $res += [string]$ws.Cells.Item($i, 1).Formula }
    $wb.Close($false)
    # Surasan khosuud Excel-iin AutoCorrect jagsaaltad bga eskh; shalgaad khasna
    $learnX = Get-Learned $acx $oldX; $inX = @{}
    $rl = $x.AutoCorrect.ReplacementList(); $cur = New-Object 'Collections.Generic.Dictionary[string,string]' ([StringComparer]::Ordinal)
    for ($i = 1; $i -le $rl.GetUpperBound(0); $i++) { $cur[[string]$rl[$i, 1]] = [string]$rl[$i, 2] }
    foreach ($e in $learnX) { $q = $e.Split("`t"); $inX[$e] = ($cur.ContainsKey($q[0]) -and $cur[$q[0]] -ceq $q[1]); if ($inX[$e]) { [void]$x.AutoCorrect.DeleteReplacement($q[0]) } }
  } finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
  Test-Learned 'Excel' $learnX $inX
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
  Set-Bytes $acw $logW; Set-Bytes $acx $logX
  Remove-Item "$auto.txt", "$auto.log", "$auto.png" -ErrorAction SilentlyContinue
  Start-Sleep -Milliseconds 800
  Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $beforeW -notcontains $_.Id } | Stop-Process -Force
  Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $beforeX -notcontains $_.Id } | Stop-Process -Force
  Get-Process MongolSpell -ErrorAction SilentlyContinue | Stop-Process -Force
}
Write-Host "Screenshots: $tmp"
if ($fail) { Write-Host "FAILED: $fail"; exit 1 } else { Write-Host 'ALL OK' }
