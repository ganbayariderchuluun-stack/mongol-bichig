# Монгол бичгийн хөрвүүлэлт: VBA (Excel =MONGOL(), dist\office\MongolBichig.xlam) = JS (conv.js) эсэхийг шалгана.
#   powershell -ExecutionPolicy Bypass -File tools\convparity.ps1
# Шинэ, нууц Excel нээнэ (хэрэглэгчийн Excel-д хүрэхгүй). Үгийн сангийн файлыг суулгасан хавтас руу хуулна
# (VBA тэндээс уншдаг) — суулгагч ч мөн тэнд хуулдаг тул хор хөнөөлгүй. Лиценз/туршилт хүчинтэй байх ёстой.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('mbconv-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory $tmp | Out-Null
$inst = Join-Path $env:LOCALAPPDATA 'Programs\MongolBichig'
New-Item -ItemType Directory -Force $inst | Out-Null
Copy-Item (Join-Path $root 'dist\dict\mongol-script.txt') (Join-Path $inst 'mongol-script.txt') -Force
Copy-Item (Join-Path $root 'dist\dict\mongol-script-toli.txt') (Join-Path $inst 'mongol-script-toli.txt') -Force
Copy-Item (Join-Path $root 'dist\office\MongolBichig.xlam') "$tmp\MongolBichig.xlam"
# Туршилтын үгс: түгээмэл үгс + нөхцөлтэй хэлбэрүүд + үгийн сангүй үгс; JS хариу
$js = @'
const c=require(process.argv[2]+'/conv.js'),fs=require('fs');
const ws=new Set(fs.readFileSync(process.argv[2]+'/spell/common-mn.txt','utf8').split('\n').filter(l=>!l.startsWith('#')).join(' ').split(/\s+/).filter(Boolean).map(w=>w.toLowerCase()));
for(const w of 'гээд байсан санасан мэдэхгүй хэргийн хүүхдийн мөнгөө номоо ярьсан ажилласан сураад явна улсын хотын баатар хээр Монгол Улаанбаатар зыхтест сургуулийн ирээрэй байхаар гэрээ гэрээний гэрээнд гэрээнээс түрээсийн байранд хугацаанд захиалгыг хариуцлагын мөнгийг мөрөнд нэгэнд дэлхийний таныг үнийн'.split(' '))ws.add(w);
for(const w of Object.keys(c.toli).filter((_,i)=>i%9===0)){ws.add(w);if(w.endsWith('х'))ws.add(w.slice(0,-1)+'сан');else ws.add(w+'ын')}
ws.add('\u182e\u1821\u1833\u1821\u1889\u1821 \u1821\u1888\u1821');ws.add('хаанаас вэ');ws.add('\u1830\u1820\u1836\u1822\u1828 \u182a\u1820\u1836\u1822\u1828\u180e\u1820');
const out=[...ws].map(w=>w+'\t'+c.convert(w).map(p=>p.t).join(''));
fs.writeFileSync(process.argv[3],out.join('\n'),'utf8');
'@
Set-Content "$tmp\gen.js" $js -Encoding UTF8
node "$tmp\gen.js" $root "$tmp\expect.tsv"
$exp = [IO.File]::ReadAllLines("$tmp\expect.tsv", [Text.Encoding]::UTF8) | ForEach-Object { , ($_ -split "`t", 2) }
$x = New-Object -ComObject Excel.Application
$fail = 0
try {
  $x.DisplayAlerts = $false
  [void]$x.Workbooks.Open("$tmp\MongolBichig.xlam")
  $wb = $x.Workbooks.Add(); $ws = $wb.Worksheets.Item(1)
  $n = $exp.Count
  $arr = New-Object 'object[,]' $n, 1
  for ($i = 0; $i -lt $n; $i++) { $arr[$i, 0] = $exp[$i][0] }
  $ws.Range("A1:A$n").Value2 = $arr
  $ws.Range("B1:B$n").Formula = '=MONGOL(A1)'
  $x.CalculateFull()
  $got = $ws.Range("B1:B$n").Value2
  for ($i = 0; $i -lt $n; $i++) {
    $g = [string]$got[($i + 1), 1]
    if ($g -cne $exp[$i][1]) { $fail++; if ($fail -le 15) { Write-Host ("ЗӨРҮҮ {0}: VBA {1} | JS {2}" -f $exp[$i][0], $g, $exp[$i][1]) } }
  }
  Write-Host ("шалгасан {0} үг; зөрүү {1}" -f $n, $fail)
  $wb.Close($false)
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($x); [GC]::Collect() }
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
exit [int]($fail -gt 0)
