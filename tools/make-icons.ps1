# ILLXL brand + ribbon icons
#   pwsh -File tools\make-icons.ps1
# Draws every icon on a 128px canvas and saves downscaled PNGs to assets\icons\
#   <name>.png      32 px  (normal ribbon buttons)
#   <name>_L.png    64 px  (large ribbon buttons)
# plus assets\logo-512.png / logo-256.png for the README and releases.
# Logo = concept D: "ILL" over "XL" on a navy-to-blue tile.
Add-Type -AssemblyName System.Drawing
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot '..\assets\icons'
New-Item -ItemType Directory -Force $out | Out-Null

#---- design system ------------------------------------------------------------------
# Every icon is drawn on a 128px canvas, inside a 12px margin (live area 104px).
#   Button icons   line style: slate strokes (W = 10px, round ends) for the main shape,
#                  ILLXL blue for the part that matters. Green / red / amber only
#                  where they mean something (done / remove / warning).
#   Group icons    a rounded tile cut like the logo (r = 28) with a soft gradient and
#                  a white symbol - one color per group, so a shrunk ribbon stays readable.
#   Text symbols   one font (Segoe UI Semibold), at most two characters.
# Colors are mid-tones so every icon reads on the light AND the dark Office theme.
function C([string]$hex) { [Drawing.ColorTranslator]::FromHtml($hex) }
$INK = C '#8A94A6'                     # slate: main strokes
$BLUE = C '#3B82F6'                    # ILLXL blue (a step lighter than the logo's, for dark ribbons)
$NAVY = C '#0F172A'; $LOGOBLUE = C '#2563EB'; $CYAN = C '#38BDF8'
$GREEN = C '#22C55E'; $RED = C '#EF4444'; $AMBER = C '#F59E0B'; $WHITE = C '#FFFFFF'
$W = 10                                # stroke width
$FONT = 'Segoe UI Semibold'

#---- drawing helpers (all on the 128px canvas) -------------------------------------
function RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $p.AddArc($x, $y, 2 * $r, 2 * $r, 180, 90); $p.AddArc($x + $w - 2 * $r, $y, 2 * $r, 2 * $r, 270, 90)
    $p.AddArc($x + $w - 2 * $r, $y + $h - 2 * $r, 2 * $r, 2 * $r, 0, 90); $p.AddArc($x, $y + $h - 2 * $r, 2 * $r, 2 * $r, 90, 90)
    $p.CloseFigure(); $p
}
function Brush($color, [int]$alpha = 255) { New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb($alpha, $color)) }
function NewPen($color, [float]$w = $W, [int]$alpha = 255) {
    $p = New-Object Drawing.Pen ([Drawing.Color]::FromArgb($alpha, $color)), $w
    $p.StartCap = 'Round'; $p.EndCap = 'Round'; $p.LineJoin = 'Round'; $p
}
function Fill($cv, $color, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10, [int]$alpha = 255) {
    $cv.FillPath((Brush $color $alpha), (RoundRect $x $y $w $h $r))
}
function Stroke($cv, $color, [float]$width, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10, [switch]$Dotted) {
    $pen = NewPen $color $width
    if ($Dotted) { $pen.DashStyle = 'Dot'; $pen.DashCap = 'Round' }
    $cv.DrawPath($pen, (RoundRect $x $y $w $h $r))
}
function Txt($cv, [string]$t, [float]$size, $color, [float]$cx, [float]$cy, [string]$font = $FONT, [string]$style = 'Regular') {
    $f = New-Object Drawing.Font $font, $size, ([Drawing.FontStyle]$style), ([Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $cv.DrawString($t, $f, (Brush $color), ([Drawing.RectangleF]::new($cx - 200, $cy - 200, 400, 400)), $sf)
}
function Line($cv, $color, [float]$w, [float[]]$pts, [switch]$Arrow) {
    $pen = NewPen $color $w
    if ($Arrow) { $pen.CustomEndCap = New-Object Drawing.Drawing2D.AdjustableArrowCap 2.6, 2.6 }
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.DrawLines($pen, [Drawing.PointF[]]$p)
}
function Poly($cv, $color, [float[]]$pts, [int]$alpha = 255) {
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.FillPolygon((Brush $color $alpha), [Drawing.PointF[]]$p)
}
function Dot($cv, $color, [float]$cx, [float]$cy, [float]$r, [int]$alpha = 255) { $cv.FillEllipse((Brush $color $alpha), $cx - $r, $cy - $r, 2 * $r, 2 * $r) }
function Ring($cv, $color, [float]$cx, [float]$cy, [float]$r, [float]$w = $W) { $cv.DrawEllipse((NewPen $color $w), $cx - $r, $cy - $r, 2 * $r, 2 * $r) }
function LogoTile($cv) {
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.PointF]::new(0, 0)), ([Drawing.PointF]::new(128, 128)), $NAVY, $LOGOBLUE
    $cv.FillPath($b, (RoundRect 0 0 128 128 28))
}
# Group tile: same cut as the logo, lighter top-left to darker bottom-right
function Tile($cv, [string]$light, [string]$dark) {
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.PointF]::new(0, 0)), ([Drawing.PointF]::new(128, 128)), (C $light), (C $dark)
    $cv.FillPath($b, (RoundRect 4 4 120 120 28))
}
$T = [Drawing.Color]::FromArgb(150, 255, 255, 255)      # white tint for secondary parts on tiles
$WP = 9                                                 # stroke width on tiles

#---- the icons --------------------------------------------------------------------
$icons = [ordered]@{
    logo       = { param($cv) LogoTile $cv; Txt $cv 'ILL' 46 $WHITE 64 41 'Bahnschrift' 'Bold'; Txt $cv 'XL' 46 $CYAN 64 87 'Bahnschrift' 'Bold' }

    # ---- ILLXL group (large buttons)
    presets    = { param($cv) Stroke $cv $INK $W 34 14 80 56 12; Fill $cv $BLUE 14 46 80 66 14
                   foreach ($y in 66, 84) { Line $cv $WHITE 8 @(30, $y, 78, $y) }; Dot $cv $WHITE 30 100 4 }
    perf       = { param($cv) Poly $cv $AMBER @(76, 8, 28, 72, 60, 72, 50, 120, 100, 52, 68, 52, 84, 8) }

    # ---- Core
    refabs     = { param($cv) Txt $cv '$' 112 $BLUE 64 62 }
    refrel     = { param($cv) Txt $cv 'A' 84 $INK 42 64; Txt $cv '1' 84 $BLUE 92 64 }

    # ---- Number formats
    otherfmt   = { param($cv) Txt $cv '1' 84 $INK 36 64; Txt $cv 'E' 84 $BLUE 86 64 }
    scalediv   = { param($cv) Line $cv $INK $W @(16, 34, 50, 34); Dot $cv $INK 33 18 6; Dot $cv $INK 33 50 6; Txt $cv 'k' 104 $BLUE 86 70 }
    scalemul   = { param($cv) Line $cv $INK $W @(18, 18, 48, 48); Line $cv $INK $W @(48, 18, 18, 48); Txt $cv 'k' 104 $BLUE 86 70 }
    sign       = { param($cv) Line $cv $BLUE 12 @(64, 22, 64, 74); Line $cv $BLUE 12 @(38, 48, 90, 48); Line $cv $INK 12 @(38, 104, 90, 104) }
    div100     = { param($cv) Line $cv $INK $W @(14, 34, 48, 34); Dot $cv $INK 31 18 6; Dot $cv $INK 31 50 6; Txt $cv '%' 92 $BLUE 84 74 }
    mul100     = { param($cv) Line $cv $INK $W @(16, 18, 46, 48); Line $cv $INK $W @(46, 18, 16, 48); Txt $cv '%' 92 $BLUE 84 74 }

    # ---- Formulas
    cagr       = { param($cv) Line $cv $INK $W @(16, 14, 16, 112, 114, 112)
                   $p = NewPen $BLUE 11; $p.CustomEndCap = New-Object Drawing.Drawing2D.AdjustableArrowCap 2.6, 2.6
                   $cv.DrawBezier($p, 30, 98, 62, 96, 86, 74, 108, 24) }
    pctchg     = { param($cv) $cv.DrawPolygon((NewPen $INK $W), [Drawing.PointF[]]@([Drawing.PointF]::new(40, 20), [Drawing.PointF]::new(70, 92), [Drawing.PointF]::new(10, 92)))
                   Txt $cv '%' 66 $BLUE 98 88 }
    eqleft     = { param($cv) Line $cv $BLUE 11 @(60, 64, 16, 64) -Arrow; Line $cv $INK $W @(78, 50, 114, 50); Line $cv $INK $W @(78, 78, 114, 78) }
    growth     = { param($cv) foreach ($b in @(@(14, 84), @(46, 64), @(78, 42))) { Fill $cv $INK $b[0] $b[1] 26 (114 - $b[1]) 6 -alpha 130 }
                   Line $cv $BLUE 11 @(16, 62, 52, 40, 76, 50, 112, 16) -Arrow }

    # ---- Styles
    autocolor  = { param($cv) Fill $cv $BLUE 10 10 48 48 12; Stroke $cv $INK 8 74 14 40 40 10
                   Fill $cv $GREEN 10 70 48 48 12; Fill $cv $RED 70 70 48 48 12 }
    inputstyle = { param($cv) Fill $cv $AMBER 10 24 108 80 14 -alpha 45; Stroke $cv $AMBER 6 10 24 108 80 14 -Dotted; Txt $cv '1.0' 52 $BLUE 64 64 }
    headerstyle= { param($cv) Fill $cv $BLUE 8 30 112 68 14; Line $cv $WHITE 10 @(30, 64, 98, 64) }
    headers    = { param($cv) foreach ($x in 6, 46, 86) { Fill $cv $BLUE $x 40 36 48 10; Line $cv $WHITE 7 @(($x + 10), 64, ($x + 26), 64) } }
    variance   = { param($cv) Fill $cv $INK 8 30 52 68 12 -alpha 140; Fill $cv $BLUE 68 30 52 68 12; Txt $cv ([string][char]0x394) 46 $WHITE 94 64 }
    zerocheck  = { param($cv) Stroke $cv $GREEN $W 12 12 104 104 22; Line $cv $GREEN 12 @(36, 66, 56, 86, 92, 44) }
    zeroclear  = { param($cv) Stroke $cv $RED $W 12 12 104 104 22; Line $cv $RED 12 @(42, 42, 86, 86); Line $cv $RED 12 @(86, 42, 42, 86) }
    tabcolor   = { param($cv) $cv.DrawPolygon((NewPen $INK $W), [Drawing.PointF[]]@([Drawing.PointF]::new(14, 98), [Drawing.PointF]::new(28, 34), [Drawing.PointF]::new(100, 34), [Drawing.PointF]::new(114, 98)))
                   Fill $cv $AMBER 22 80 84 20 6 }
    cleanstyles= { param($cv) Txt $cv 'Aa' 70 $INK 54 54; Line $cv $RED 11 @(78, 78, 112, 112); Line $cv $RED 11 @(112, 78, 78, 112) }

    # ---- Unit tags: [ ] in slate, the unit in blue
    tagvalue   = { param($cv) Txt $cv '[' 100 $INK 18 60 'Segoe UI' 'Regular'; Txt $cv ']' 100 $INK 110 60 'Segoe UI' 'Regular'; Txt $cv '#' 70 $BLUE 64 64 }
    tagduration= { param($cv) Txt $cv '[' 100 $INK 18 60 'Segoe UI' 'Regular'; Txt $cv ']' 100 $INK 110 60 'Segoe UI' 'Regular'; Txt $cv 'd' 76 $BLUE 64 62 }
    tagrate    = { param($cv) Txt $cv '[' 100 $INK 18 60 'Segoe UI' 'Regular'; Txt $cv ']' 100 $INK 110 60 'Segoe UI' 'Regular'; Txt $cv '%' 66 $BLUE 64 64 }
    tagremove  = { param($cv) Txt $cv '[' 100 $INK 18 60 'Segoe UI' 'Regular'; Txt $cv ']' 100 $INK 110 60 'Segoe UI' 'Regular'
                   Line $cv $RED 11 @(46, 46, 82, 82); Line $cv $RED 11 @(82, 46, 46, 82) }

    # ---- Model tools
    hardcodes  = { param($cv) Ring $cv $INK 50 50 36; Line $cv $INK 13 @(78, 78, 112, 112); Txt $cv '#' 46 $AMBER 50 50 }
    inconsist  = { param($cv) Fill $cv $INK 6 40 32 48 8 -alpha 150; Fill $cv $RED 48 40 32 48 8; Fill $cv $INK 90 40 32 48 8 -alpha 150
                   Line $cv $WHITE 7 @(64, 52, 64, 68); Dot $cv $WHITE 64 78 4 }
    sendready  = { param($cv) Poly $cv $BLUE @(10, 62, 118, 12, 86, 116, 62, 78); Poly $cv (C '#1D4ED8') @(62, 78, 118, 12, 68, 108) }
    sheetindex = { param($cv) foreach ($y in 26, 64, 102) { Dot $cv $BLUE 20 $y 8; Line $cv $INK $W @(42, $y, 112, $y) } }
    iferror    = { param($cv) Txt $cv 'IF' 70 $BLUE 50 64; Line $cv $RED 11 @(104, 30, 104, 74); Dot $cv $RED 104 96 7 }
    roundfn    = { param($cv) Txt $cv ([string][char]0x2248) 100 $BLUE 64 58; Line $cv $INK $W @(24, 106, 104, 106) }
    update     = { param($cv) $p = NewPen $BLUE 11; $cv.DrawArc($p, 18, 18, 92, 92, 300, 290); Poly $cv $BLUE @(96, 8, 120, 42, 82, 44) }

    # ---- group icons (tiles)
    grp_number = { param($cv) Tile $cv '#34D399' '#059669'; Txt $cv '$' 70 $WHITE 46 62; Txt $cv '%' 46 $T 90 78 }
    grp_styles = { param($cv) Tile $cv '#FB7185' '#E11D48'; Txt $cv 'A' 76 $WHITE 64 54 'Segoe UI' 'Bold'
                   Fill $cv $WHITE 26 92 76 14 5 }
    grp_borders= { param($cv) Tile $cv '#94A3B8' '#475569'
                   $cv.DrawPath((NewPen $T 6), (RoundRect 26 26 76 72 6)); Line $cv $T 6 @(64, 28, 64, 96); Line $cv $T 6 @(28, 62, 100, 62)
                   Line $cv $WHITE 12 @(24, 102, 104, 102) }
    grp_formulas={ param($cv) Tile $cv '#60A5FA' '#2563EB'; Txt $cv 'fx' 72 $WHITE 64 60 'Georgia' 'Bold, Italic' }
    grp_headers= { param($cv) Tile $cv '#818CF8' '#4F46E5'; Fill $cv $WHITE 24 28 80 26 8
                   Line $cv $WHITE 11 @(40, 80, 56, 96, 90, 64) }
    grp_tags   = { param($cv) Tile $cv '#FBBF24' '#D97706'
                   Poly $cv $WHITE @(22, 40, 82, 40, 108, 64, 82, 88, 22, 88); Dot $cv (C '#D97706') 82 64 7 }
    grp_trace  = { param($cv) Tile $cv '#22D3EE' '#0891B2'
                   Line $cv $T $WP @(40, 40, 80, 60); Line $cv $T $WP @(40, 88, 80, 68)
                   Dot $cv $WHITE 36 38 13; Dot $cv $WHITE 36 90 13; Dot $cv $WHITE 92 64 15 }
    grp_model  = { param($cv) Tile $cv '#A78BFA' '#7C3AED'; Ring $cv $WHITE 56 56 26 $WP; Line $cv $WHITE 13 @(76, 76, 100, 100)
                   Line $cv $WHITE 8 @(44, 56, 53, 65, 69, 47) }
    grp_workbook={ param($cv) Tile $cv '#2DD4BF' '#0D9488'
                   Poly $cv $WHITE @(32, 22, 80, 22, 98, 40, 98, 106, 32, 106); Poly $cv $T @(80, 22, 80, 40, 98, 40)
                   $cv.FillRectangle((Brush (C '#0D9488')), 32, 48, 66, 12)
                   foreach ($y in 74, 90) { Line $cv (C '#99F6E4') 5 @(40, $y, 90, $y) }; Line $cv (C '#99F6E4') 5 @(62, 64, 62, 100) }
    grp_tools  = { param($cv) Tile $cv '#64748B' '#334155'; $g = Brush $WHITE
                   for ($a = 0; $a -lt 360; $a += 45) {
                       $m = New-Object Drawing.Drawing2D.Matrix; $m.RotateAt($a, [Drawing.PointF]::new(64, 64)); $cv.Transform = $m
                       $cv.FillRectangle($g, 55, 20, 18, 20); $cv.ResetTransform() }
                   Dot $cv $WHITE 64 64 30; Dot $cv (C '#475569') 64 64 12 }
}

#---- render ---------------------------------------------------------------------------
function Render($draw, [int]$size, [string]$path) {
    $big = New-Object Drawing.Bitmap 128, 128
    $cv = [Drawing.Graphics]::FromImage($big)
    $cv.SmoothingMode = 'AntiAlias'; $cv.TextRenderingHint = 'AntiAlias'; $cv.Clear([Drawing.Color]::Transparent)
    & $draw $cv
    $small = New-Object Drawing.Bitmap $size, $size
    $sg = [Drawing.Graphics]::FromImage($small)
    $sg.InterpolationMode = 'HighQualityBicubic'; $sg.PixelOffsetMode = 'HighQuality'; $sg.CompositingQuality = 'HighQuality'
    $sg.DrawImage($big, 0, 0, $size, $size)
    $small.Save($path, [Drawing.Imaging.ImageFormat]::Png)
    $sg.Dispose(); $cv.Dispose(); $small.Dispose(); $big.Dispose()
}
foreach ($name in $icons.Keys) {
    Render $icons[$name] 32 "$out\$name.png"
    Render $icons[$name] 64 "$out\${name}_L.png"
}
Render $icons['logo'] 512 (Join-Path $PSScriptRoot '..\assets\logo-512.png')
Render $icons['logo'] 256 (Join-Path $PSScriptRoot '..\assets\logo-256.png')

#---- contact sheet for review (tools\icons-sheet.png, not shipped) -------------------
$names = @($icons.Keys); $cols = 8; $cell = 120
$sheet = New-Object Drawing.Bitmap ($cols * $cell), ([math]::Ceiling($names.Count / $cols) * $cell)
$sh = [Drawing.Graphics]::FromImage($sheet); $sh.Clear([Drawing.Color]::FromArgb(243, 243, 243)); $sh.TextRenderingHint = 'AntiAlias'
for ($i = 0; $i -lt $names.Count; $i++) {
    $x = ($i % $cols) * $cell; $y = [math]::Floor($i / $cols) * $cell
    $L = [Drawing.Image]::FromFile((Resolve-Path "$out\$($names[$i])_L.png")); $S = [Drawing.Image]::FromFile((Resolve-Path "$out\$($names[$i]).png"))
    $sh.DrawImage($L, $x + 8, $y + 10, 64, 64); $sh.DrawImage($S, $x + 80, $y + 26, 32, 32)
    Txt $sh $names[$i] 12 $INK ($x + 60) ($y + 96) 'Segoe UI' 'Regular'
    $L.Dispose(); $S.Dispose()
}
$sheet.Save((Join-Path $PSScriptRoot 'icons-sheet.png'))
"icons: $($names.Count)  -> $out"
