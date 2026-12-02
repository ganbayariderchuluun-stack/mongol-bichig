# App icons (PNG + ICO): assets\icon-*.png, assets\app.ico
# Usage: powershell -ExecutionPolicy Bypass -File tools\icons.ps1
Add-Type -AssemblyName System.Drawing
$root = Split-Path $PSScriptRoot -Parent
$dir = Join-Path $root 'assets'
New-Item -ItemType Directory -Force $dir | Out-Null

# Word "mongol" (U+182E 1823 1829 182D 1823 182F), rotated to read top-to-bottom
$script:Glyph = -join ([char[]](0x182E, 0x1823, 0x1829, 0x182D, 0x1823, 0x182F))
$script:Rot = 90

function New-Icon([int]$s) {
  $bmp = New-Object System.Drawing.Bitmap $s, $s
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
  $r = [Math]::Max(2, [int]($s * 0.2))
  $path = New-Object System.Drawing.Drawing2D.GraphicsPath
  $d = 2 * $r; $w = $s - 1
  $path.AddArc(0, 0, $d, $d, 180, 90); $path.AddArc($w - $d, 0, $d, $d, 270, 90)
  $path.AddArc($w - $d, $w - $d, $d, $d, 0, 90); $path.AddArc(0, $w - $d, $d, $d, 90, 90); $path.CloseFigure()
  $g.FillPath((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(31, 42, 92))), $path)
  # Mongolian letter MA (U+182E), vertical, gold
  $gp = New-Object System.Drawing.Drawing2D.GraphicsPath
  $ff = New-Object System.Drawing.FontFamily 'Mongolian Baiti'
  $gp.AddString($script:Glyph, $ff, 0, [single]100, (New-Object System.Drawing.PointF 0, 0), [System.Drawing.StringFormat]::GenericTypographic)
  $m = New-Object System.Drawing.Drawing2D.Matrix
  $m.Rotate($script:Rot); $gp.Transform($m)
  $bb = $gp.GetBounds()
  $k = [Math]::Min($s * 0.72 / $bb.Width, $s * 0.72 / $bb.Height)
  $m = New-Object System.Drawing.Drawing2D.Matrix
  $m.Translate($s / 2, $s / 2); $m.Scale($k, $k); $m.Translate(-($bb.X + $bb.Width / 2), -($bb.Y + $bb.Height / 2))
  $gp.Transform($m)
  $gold = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(226, 181, 83))
  $g.FillPath($gold, $gp)
  $g.Dispose()
  return $bmp
}

$pngs = @{}
foreach ($s in 16, 32, 48, 64, 80, 128, 256) {
  $b = New-Icon $s
  $f = Join-Path $dir "icon-$s.png"
  $b.Save($f, [System.Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
  $pngs[$s] = [IO.File]::ReadAllBytes($f)
}

# PNG-in-ICO (Vista+): 16, 32, 48, 256
$sizes = 16, 32, 48, 256
$ms = New-Object IO.MemoryStream; $bw = New-Object IO.BinaryWriter $ms
$bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]$sizes.Count)
$off = 6 + 16 * $sizes.Count
foreach ($s in $sizes) {
  $len = $pngs[$s].Length; $b = if ($s -ge 256) { 0 } else { $s }
  $bw.Write([byte]$b); $bw.Write([byte]$b); $bw.Write([byte]0); $bw.Write([byte]0)
  $bw.Write([uint16]1); $bw.Write([uint16]32); $bw.Write([uint32]$len); $bw.Write([uint32]$off); $off += $len
}
foreach ($s in $sizes) { $bw.Write($pngs[$s]) }
[IO.File]::WriteAllBytes((Join-Path $dir 'app.ico'), $ms.ToArray())
Remove-Item (Join-Path $dir 'icon-48.png'), (Join-Path $dir 'icon-256.png')
"Icons: $dir"
