# Builds "Exam Room Builder.exe" (one file with the whole app inside).
# Run:  powershell -ExecutionPolicy Bypass -File .\launcher\build.ps1
# Uses the C# compiler that comes with Windows (.NET Framework 4) - nothing to install.
$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$app  = Split-Path -Parent $here
$csc  = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe" }
Add-Type -AssemblyName System.Drawing

# ---- icon: blue tile, white exam sheet, green tick (PNG images inside a multi-size .ico) ----
function New-IconPng([int]$size) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = "AntiAlias"; $g.Clear([System.Drawing.Color]::Transparent)
    $s = $size / 256.0
    $tile = New-Object System.Drawing.Drawing2D.GraphicsPath
    $r = 48 * $s; $x = 8 * $s; $w = 240 * $s
    $tile.AddArc($x, $x, $r, $r, 180, 90); $tile.AddArc($x + $w - $r, $x, $r, $r, 270, 90)
    $tile.AddArc($x + $w - $r, $x + $w - $r, $r, $r, 0, 90); $tile.AddArc($x, $x + $w - $r, $r, $r, 90, 90); $tile.CloseFigure()
    $g.FillPath((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(31, 78, 121))), $tile)
    $g.FillRectangle([System.Drawing.Brushes]::White, [float](64 * $s), [float](40 * $s), [float](128 * $s), [float](168 * $s))
    $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(160, 175, 190)), ([float][Math]::Max(1, 8 * $s))
    foreach ($yy in 80, 108, 136) { $g.DrawLine($pen, [float](84 * $s), [float]($yy * $s), [float](172 * $s), [float]($yy * $s)) }
    $tick = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(46, 160, 90)), ([float][Math]::Max(2, 22 * $s))
    $tick.StartCap = "Round"; $tick.EndCap = "Round"; $tick.LineJoin = "Round"
    $g.DrawLines($tick, [System.Drawing.PointF[]]@((New-Object System.Drawing.PointF (120 * $s), (176 * $s)), (New-Object System.Drawing.PointF (148 * $s), (204 * $s)), (New-Object System.Drawing.PointF (212 * $s), (136 * $s))))
    $g.Dispose()
    $ms = New-Object System.IO.MemoryStream; $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    return ,$ms.ToArray()
}
$sizes = @(16, 24, 32, 48, 64, 128, 256)
$pngs = @(); foreach ($sz in $sizes) { $pngs += ,(New-IconPng $sz) }
$ico = New-Object System.IO.MemoryStream; $bw = New-Object System.IO.BinaryWriter $ico
$bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]$sizes.Count)
$offset = 6 + 16 * $sizes.Count
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $d = $sizes[$i] % 256
    $bw.Write([byte]$d); $bw.Write([byte]$d); $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([uint16]1); $bw.Write([uint16]32); $bw.Write([uint32]$pngs[$i].Length); $bw.Write([uint32]$offset)
    $offset += $pngs[$i].Length
}
foreach ($p in $pngs) { $bw.Write($p) }
$bw.Flush()
$icoPath = Join-Path $here "ExamRoomBuilder.ico"
[System.IO.File]::WriteAllBytes($icoPath, $ico.ToArray())

# ---- embed the app files ----
$files = @("ExamBuilder.ps1", "README.txt", "RoomTemplate\ExamRoom.ps1") + @(Get-ChildItem (Join-Path $app "Samples") -File | ForEach-Object { "Samples\" + $_.Name })
$res = @()
foreach ($f in $files) {
    $full = Join-Path $app $f
    if (-not (Test-Path -LiteralPath $full)) { throw "missing: $full" }
    $res += ('/resource:"' + $full + '",app/' + ($f -replace '\\', '/'))
}
$res += ('/resource:"' + $icoPath + '",app/ExamRoomBuilder.ico')     # also used as the window icon
$out = Join-Path $app "Exam Room Builder.exe"
$argsList = @("/nologo", "/target:winexe", "/optimize+", "/platform:anycpu", ('/out:"' + $out + '"'), ('/win32icon:"' + $icoPath + '"'),
              "/reference:System.Windows.Forms.dll") + $res + @(('"' + (Join-Path $here "Launcher.cs") + '"'))
$p = Start-Process -FilePath $csc -ArgumentList $argsList -NoNewWindow -Wait -PassThru -RedirectStandardOutput (Join-Path $here "build.log")
Get-Content (Join-Path $here "build.log")
if ($p.ExitCode -ne 0) { throw "compile failed (exit $($p.ExitCode))" }
"built: $out  (" + (Get-Item -LiteralPath $out).Length + " bytes, " + $files.Count + " files inside)"
