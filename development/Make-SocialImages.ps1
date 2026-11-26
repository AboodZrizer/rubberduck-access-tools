<# Makes the pictures for posts about Rubberduck Access Tools from the screenshots in docs\screenshots:
   a cover (1200 x 630) and a before/after picture (1200 x 630). Output: docs\social. #>
param([string]$Root = (Split-Path $PSScriptRoot -Parent))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$shots = Join-Path $Root 'docs\screenshots'
$out = Join-Path $Root 'docs\social'
New-Item -ItemType Directory -Force $out | Out-Null
$teal = [Drawing.Color]::FromArgb(14, 124, 134); $ink = [Drawing.Color]::FromArgb(31, 41, 51); $paper = [Drawing.Color]::FromArgb(246, 248, 250)

function New-Canvas { $b = New-Object Drawing.Bitmap 1200, 630; $g = [Drawing.Graphics]::FromImage($b); $g.SmoothingMode = 'AntiAlias'; $g.InterpolationMode = 'HighQualityBicubic'; $g.TextRenderingHint = 'ClearTypeGridFit'; $g.Clear($paper); return $b, $g }
function Draw-Shot($g, [string]$file, [int]$x, [int]$y, [int]$w, [int]$h) {
    $img = [Drawing.Image]::FromFile((Join-Path $shots $file))
    $scale = [Math]::Min($w / $img.Width, $h / $img.Height); $dw = [int]($img.Width * $scale); $dh = [int]($img.Height * $scale)
    $dx = $x + [int](($w - $dw) / 2); $dy = $y + [int](($h - $dh) / 2)
    $shadow = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(40, 0, 0, 0)); $g.FillRectangle($shadow, $dx + 4, $dy + 6, $dw, $dh); $shadow.Dispose()
    $g.DrawImage($img, $dx, $dy, $dw, $dh); $pen = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(200, 210, 220)); $g.DrawRectangle($pen, $dx, $dy, $dw, $dh); $pen.Dispose(); $img.Dispose()
}
function Text($g, [string]$text, [string]$font, [float]$size, [Drawing.FontStyle]$style, [Drawing.Color]$color, [float]$x, [float]$y) {
    $f = New-Object Drawing.Font($font, $size, $style, [Drawing.GraphicsUnit]::Pixel); $b = New-Object Drawing.SolidBrush $color; $g.DrawString($text, $f, $b, $x, $y); $f.Dispose(); $b.Dispose()
}

# Cover
$b, $g = New-Canvas
$band = New-Object Drawing.SolidBrush $teal; $g.FillRectangle($band, 0, 0, 1200, 150); $band.Dispose()
Text $g 'Rubberduck Access Tools' 'Segoe UI Semibold' 50 'Regular' ([Drawing.Color]::White) 40 22
Text $g 'Free, open-source productivity tools for Microsoft Access developers' 'Segoe UI' 24 'Regular' ([Drawing.Color]::FromArgb(225, 245, 246)) 44 92
Draw-Shot $g '30-ribbon-designer.png' 30 175 560 330
Draw-Shot $g '36-theme-from-ai.png' 610 175 560 330
Text $g 'Ribbon & right-click menu designers  •  Form styling & themes  •  Git for Access  •  Rename everywhere  •  AI assistant' 'Segoe UI' 20 'Regular' $ink 40 540
Text $g 'github.com/AboodZrizer/rubberduck-access-tools   —   GPLv3, based on Rubberduck' 'Segoe UI' 18 'Regular' ([Drawing.Color]::FromArgb(90, 100, 110)) 40 580
$b.Save((Join-Path $out 'cover.png')); $g.Dispose(); $b.Dispose()

# Before / after
$b, $g = New-Canvas
Text $g 'One click: modern forms' 'Segoe UI Semibold' 40 'Regular' $ink 40 24
Text $g 'Theme colours, one font, flat rounded buttons, header band, alternating rows — and Undo.' 'Segoe UI' 21 'Regular' ([Drawing.Color]::FromArgb(70, 80, 90)) 42 82
Text $g 'Before' 'Segoe UI Semibold' 24 'Regular' ([Drawing.Color]::FromArgb(160, 60, 60)) 40 140
Text $g 'After' 'Segoe UI Semibold' 24 'Regular' $teal 620 140
Draw-Shot $g '33-form-before-styling.png' 30 180 560 400
Draw-Shot $g '34-form-after-styling.png' 610 180 560 400
$b.Save((Join-Path $out 'before-after.png')); $g.Dispose(); $b.Dispose()
Get-ChildItem $out -Filter *.png | ForEach-Object { "$($_.Name) $($_.Length)" }
