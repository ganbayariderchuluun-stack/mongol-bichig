# Builds dist\office\MongolBichig.dotm (Word) and MongolBichig.xlam (Excel) from dist\vba\*.bas
# Requires: Word/Excel "Trust access to the VBA project object model" (AccessVBOM=1) while building.
# Usage: powershell -ExecutionPolicy Bypass -File build\build-office.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$vba = Join-Path $root 'dist\vba'
$out = Join-Path $root 'dist\office'
New-Item -ItemType Directory -Force $out | Out-Null

Push-Location $root
try {
  node -e "const {data}=require('./conv.js');require('fs').writeFileSync('data.json',JSON.stringify(data))"
  if ($LASTEXITCODE) { throw 'data.json failed' }
  py -I gen.py
  if ($LASTEXITCODE) { throw 'gen.py failed' }
} finally { Pop-Location }

foreach ($a in 'Word', 'Excel') {
  $v = (Get-ItemProperty "HKCU:\Software\Microsoft\Office\16.0\$a\Security" -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
  if ($v -ne 1) { throw "$a : AccessVBOM is off. Enable 'Trust access to the VBA project object model' to build." }
}

function Release($o) { if ($o) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }

# ---- Word (.dotm) -------------------------------------------------------
$dotm = Join-Path $out 'MongolBichig.dotm'
if (Test-Path $dotm) { Remove-Item $dotm }
$w = New-Object -ComObject Word.Application
try {
  $w.Visible = $false; $w.DisplayAlerts = 0
  $doc = $w.Documents.Add()
  [void]$doc.VBProject.VBComponents.Import((Join-Path $vba 'MongolBichigCore.bas'))
  [void]$doc.VBProject.VBComponents.Import((Join-Path $vba 'MongolBichigWord.bas'))
  $doc.VBProject.Name = 'MongolBichig'
  $doc.SaveAs2($dotm, 15)   # wdFormatXMLTemplateMacroEnabled
  $doc.Close(0)
} finally { $w.Quit(0); Release $w }

# ---- Excel (.xlam) ------------------------------------------------------
$xlam = Join-Path $out 'MongolBichig.xlam'
if (Test-Path $xlam) { Remove-Item $xlam }
$x = New-Object -ComObject Excel.Application
try {
  $x.Visible = $false; $x.DisplayAlerts = $false
  $wb = $x.Workbooks.Add()
  [void]$wb.VBProject.VBComponents.Import((Join-Path $vba 'MongolBichigCore.bas'))
  [void]$wb.VBProject.VBComponents.Import((Join-Path $vba 'MongolBichigExcel.bas'))
  $wb.VBProject.Name = 'MongolBichig'
  $wb.SaveAs($xlam, 55)     # xlOpenXMLAddIn
  $wb.Close($false)
} finally { $x.Quit(); Release $x }

[GC]::Collect(); [GC]::WaitForPendingFinalizers()

$icon = Join-Path $root 'assets\icon-64.png'
py -I (Join-Path $PSScriptRoot 'inject_ui.py') $dotm (Join-Path $vba 'customUI-word.xml') $icon
py -I (Join-Path $PSScriptRoot 'inject_ui.py') $xlam (Join-Path $vba 'customUI-excel.xml') $icon
Get-ChildItem $out | Select-Object Name, Length
