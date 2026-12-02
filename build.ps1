# Full build: data.json -> VBA modules -> .dotm/.xlam -> web (manifest) -> installer -> web (with installer)
# Usage: powershell -ExecutionPolicy Bypass -File build.ps1
$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
  function Step($name, [scriptblock]$cmd) { Write-Host "== $name"; & $cmd; if ($LASTEXITCODE) { throw "$name failed ($LASTEXITCODE)" } }
  Step 'dictionary' { node tools/dict-build.js }
  Step 'data.json' { node -e "const {data}=require('./conv.js');require('fs').writeFileSync('data.json',JSON.stringify(data))" }
  Step 'VBA modules' { py -I gen.py }
  Step '.dotm / .xlam' { py -I build/vbaproj.py }
  Step 'web (manifest)' { node build/build-web.js }
  Step 'installer' { node build/build-installer.js }
  Step 'spell parity (C# = JS)' { node tools/spellparity.js }
  Step 'web (final)' { node build/build-web.js }
} finally { Pop-Location }
