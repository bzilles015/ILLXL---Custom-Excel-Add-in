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

#---- palette ---------------------------------------------------------------------
function C([string]$hex) { [Drawing.ColorTranslator]::FromHtml($hex) }
$INK = C '#8A94A6'                     # mid-gray: readable on light AND dark Office themes
$BLUE = C '#2563EB'; $NAVY = C '#0F172A'; $CYAN = C '#38BDF8'
$GREEN = C '#16A34A'; $RED = C '#DC2626'; $AMBER = C '#F59E0B'; $WHITE = C '#FFFFFF'

#---- drawing helpers (all on the 128px canvas) -------------------------------------
function RoundRect([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $p.AddArc($x, $y, 2 * $r, 2 * $r, 180, 90); $p.AddArc($x + $w - 2 * $r, $y, 2 * $r, 2 * $r, 270, 90)
    $p.AddArc($x + $w - 2 * $r, $y + $h - 2 * $r, 2 * $r, 2 * $r, 0, 90); $p.AddArc($x, $y + $h - 2 * $r, 2 * $r, 2 * $r, 90, 90)
    $p.CloseFigure(); $p
}
function Fill($cv, $color, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10) {
    $cv.FillPath((New-Object Drawing.SolidBrush $color), (RoundRect $x $y $w $h $r))
}
function Stroke($cv, $color, [float]$width, [float]$x, [float]$y, [float]$w, [float]$h, [float]$r = 10, [switch]$Dotted) {
    $pen = New-Object Drawing.Pen $color, $width
    if ($Dotted) { $pen.DashStyle = 'Dot' }
    $cv.DrawPath($pen, (RoundRect $x $y $w $h $r))
}
function Txt($cv, [string]$t, [float]$size, $color, [float]$cx, [float]$cy, [string]$font = 'Bahnschrift', [string]$style = 'Bold') {
    $f = New-Object Drawing.Font $font, $size, ([Drawing.FontStyle]$style), ([Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $cv.DrawString($t, $f, (New-Object Drawing.SolidBrush $color), ([Drawing.RectangleF]::new($cx - 200, $cy - 200, 400, 400)), $sf)
}
function Line($cv, $color, [float]$w, [float[]]$pts, [switch]$Arrow) {
    $pen = New-Object Drawing.Pen $color, $w; $pen.StartCap = 'Round'; $pen.EndCap = 'Round'; $pen.LineJoin = 'Round'
    if ($Arrow) { $pen.CustomEndCap = New-Object Drawing.Drawing2D.AdjustableArrowCap 3, 3 }
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.DrawLines($pen, [Drawing.PointF[]]$p)
}
function Poly($cv, $color, [float[]]$pts) {
    $p = for ($i = 0; $i -lt $pts.Count; $i += 2) { [Drawing.PointF]::new($pts[$i], $pts[$i + 1]) }
    $cv.FillPolygon((New-Object Drawing.SolidBrush $color), [Drawing.PointF[]]$p)
}
function LogoTile($cv) {
    $b = New-Object Drawing.Drawing2D.LinearGradientBrush ([Drawing.PointF]::new(0, 0)), ([Drawing.PointF]::new(128, 128)), $NAVY, $BLUE
    $cv.FillPath($b, (RoundRect 0 0 128 128 28))
}

#---- the icons --------------------------------------------------------------------
$icons = [ordered]@{
    logo       = { param($cv) LogoTile $cv; Txt $cv 'ILL' 46 $WHITE 64 41; Txt $cv 'XL' 46 $CYAN 64 87 }
    presets    = { param($cv) Fill $cv $CYAN 40 10 76 56 12; Fill $cv $BLUE 26 36 76 56 12; Fill $cv $NAVY 12 62 76 56 12
                   Txt $cv 'Aa' 30 $WHITE 50 90 }
    perf       = { param($cv) Poly $cv $AMBER @(74, 6, 26, 72, 58, 72, 46, 122, 102, 48, 68, 48, 84, 6) }
    refabs     = { param($cv) Txt $cv '$' 118 $BLUE 64 66 }
    refrel     = { param($cv) Txt $cv 'A1' 74 $BLUE 64 66 }
    otherfmt   = { param($cv) Txt $cv 'A' 70 $INK 38 66; Txt $cv 'E' 70 $BLUE 92 66 }
    scalediv   = { param($cv) Txt $cv ([string][char]0xF7) 64 $INK 34 38; Txt $cv 'k' 92 $BLUE 80 76 }
    scalemul   = { param($cv) Txt $cv ([string][char]0xD7) 64 $INK 34 38; Txt $cv 'k' 92 $BLUE 80 76 }
    sign       = { param($cv) Txt $cv ([string][char]0xB1) 118 $BLUE 64 62 }
    div100     = { param($cv) Txt $cv ([string][char]0xF7) 60 $INK 32 38; Txt $cv '%' 80 $BLUE 80 76 }
    mul100     = { param($cv) Txt $cv ([string][char]0xD7) 60 $INK 32 38; Txt $cv '%' 80 $BLUE 80 76 }
    cagr       = { param($cv) Line $cv $INK 8 @(14, 10, 14, 114, 118, 114)
                   Line $cv $BLUE 10 @(26, 100, 52, 92, 78, 74, 104, 26) -Arrow }
    pctchg     = { param($cv) Txt $cv ([string][char]0x394) 92 $INK 44 62; Txt $cv '%' 56 $BLUE 98 86 }
    eqleft     = { param($cv) Line $cv $BLUE 10 @(64, 64, 18, 64) -Arrow; Txt $cv '=' 84 $INK 94 60 }
    growth     = { param($cv) Line $cv $GREEN 12 @(12, 104, 46, 70, 70, 88, 112, 34) -Arrow }
    autocolor  = { param($cv) Fill $cv $BLUE 8 8 52 52 10; Fill $cv (C '#111827') 68 8 52 52 10
                   Fill $cv $GREEN 8 68 52 52 10; Fill $cv $RED 68 68 52 52 10 }
    inputstyle = { param($cv) Fill $cv (C '#FFF2CC') 10 22 108 84 8; Stroke $cv $INK 5 10 22 108 84 8 -Dotted
                   Txt $cv '1.0' 52 $BLUE 64 66 }
    headerstyle= { param($cv) Fill $cv $NAVY 6 30 116 68 8; Fill $cv $WHITE 24 56 80 16 6 }
    headers    = { param($cv) foreach ($x in 4, 46, 88) { Fill $cv $NAVY $x 38 36 52 6; Fill $cv $WHITE ($x + 8) 58 20 10 4 } }
    variance   = { param($cv) Fill $cv $NAVY 6 18 116 92 12; Txt $cv ([string][char]0x394) 72 $WHITE 46 64; Txt $cv '%' 44 $CYAN 94 74 }
    zerocheck  = { param($cv) Fill $cv (C '#DCFCE7') 10 10 108 108 16; Stroke $cv $GREEN 6 10 10 108 108 16
                   Line $cv $GREEN 13 @(34, 66, 56, 88, 96, 40) }
    zeroclear  = { param($cv) Fill $cv (C '#FEE2E2') 10 10 108 108 16; Stroke $cv $RED 6 10 10 108 108 16
                   Line $cv $RED 12 @(40, 40, 88, 88); Line $cv $RED 12 @(88, 40, 40, 88) }
    tabcolor   = { param($cv) Poly $cv $INK @(8, 104, 22, 34, 106, 34, 120, 104); Poly $cv $WHITE @(18, 98, 29, 42, 99, 42, 110, 98)
                   Fill $cv $AMBER 22 82 84 14 3 }
    tagvalue   = { param($cv) Txt $cv '[#]' 70 $BLUE 64 64 }
    tagduration= { param($cv) Txt $cv '[d]' 70 $BLUE 64 64 }
    tagrate    = { param($cv) Txt $cv '[%]' 66 $BLUE 64 64 }
    tagremove  = { param($cv) Txt $cv '[ ]' 70 $INK 64 64; Line $cv $RED 11 @(26, 104, 102, 24) }
    cleanstyles= { param($cv) Txt $cv 'Aa' 70 $INK 58 56; Line $cv $RED 10 @(70, 118, 118, 70); Line $cv $RED 10 @(70, 70, 118, 118) }
    # ---- Model Tools
    hardcodes  = { param($cv) Txt $cv '#' 92 $BLUE 50 52; $p = New-Object Drawing.Pen $AMBER, 11
                   $cv.DrawEllipse($p, 8, 8, 84, 84); Line $cv $AMBER 14 @(84, 84, 118, 118) }
    inconsist  = { param($cv) Fill $cv $INK 6 46 30 36 6; Fill $cv $RED 49 46 30 36 6; Fill $cv $INK 92 46 30 36 6
                   Txt $cv '!' 44 $WHITE 64 64 }
    sendready  = { param($cv) Poly $cv $BLUE @(8, 60, 120, 10, 88, 118, 62, 76); Poly $cv (C '#1D4ED8') @(62, 76, 120, 10, 70, 110) }
    sheetindex = { param($cv) foreach ($y in 22, 56, 90) { Fill $cv $BLUE 10 ($y - 8) 18 18 4; Fill $cv $INK 38 ($y - 5) 80 12 4 } }
    iferror    = { param($cv) Txt $cv 'IF' 64 $BLUE 46 52; Txt $cv '!' 64 $RED 102 52; Line $cv $INK 6 @(14, 104, 114, 104) }
    roundfn    = { param($cv) Txt $cv '1.5' 54 $INK 64 40; Line $cv $BLUE 8 @(64, 62, 64, 92) -Arrow; Txt $cv '2' 40 $BLUE 64 112 }
    update     = { param($cv) $p = New-Object Drawing.Pen $GREEN, 12; $p.EndCap = 'Round'; $p.StartCap = 'Round'
                   $cv.DrawArc($p, 18, 18, 92, 92, 300, 290); Poly $cv $GREEN @(96, 6, 120, 40, 82, 44) }
    # ---- group icons: shown when Excel shrinks a whole group to one button on a
    #      narrow window. Each has its own color + shape so they don't blend.
    grp_number = { param($cv) Fill $cv $GREEN 4 4 120 120 22; Txt $cv '$' 74 $WHITE 42 62; Txt $cv '%' 56 (C '#BBF7D0') 92 74 }
    grp_styles = { param($cv) $b = { param($c) New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(225, $c)) }
                   $cv.FillEllipse((& $b $RED), 8, 10, 70, 70); $cv.FillEllipse((& $b $AMBER), 50, 10, 70, 70)
                   $cv.FillEllipse((& $b $BLUE), 29, 50, 70, 70) }
    grp_borders= { param($cv) Stroke $cv $INK 5 12 12 104 104 4; Line $cv $INK 4 @(64, 14, 64, 114); Line $cv $INK 4 @(14, 64, 114, 64)
                   Line $cv $CYAN 12 @(8, 116, 120, 116) }
    grp_formulas={ param($cv) Fill $cv $BLUE 4 4 120 120 22; Txt $cv 'fx' 78 $WHITE 64 60 'Georgia' 'Bold, Italic' }
    grp_headers= { param($cv) Fill $cv $NAVY 6 10 116 40 8; Fill $cv $WHITE 22 24 60 12 5
                   $cv.FillEllipse((New-Object Drawing.SolidBrush $GREEN), 40, 56, 66, 66)
                   Line $cv $WHITE 10 @(56, 90, 68, 102, 90, 76) }
    grp_tags   = { param($cv) Poly $cv $AMBER @(6, 36, 84, 36, 122, 64, 84, 92, 6, 92)
                   $cv.FillEllipse((New-Object Drawing.SolidBrush $WHITE), 88, 56, 16, 16); Txt $cv 'mln' 32 $NAVY 44 64 }
    grp_trace  = { param($cv) Line $cv $INK 7 @(30, 30, 86, 60) -Arrow; Line $cv $INK 7 @(30, 98, 86, 68) -Arrow
                   foreach ($n in @(@(24, 26, $CYAN), @(24, 102, $CYAN), @(104, 64, $BLUE))) {
                       $cv.FillEllipse((New-Object Drawing.SolidBrush $n[2]), $n[0] - 18, $n[1] - 18, 36, 36) } }
    grp_model  = { param($cv) $p = New-Object Drawing.Pen $AMBER, 12; $cv.DrawEllipse($p, 10, 10, 78, 78)
                   Line $cv $AMBER 16 @(80, 80, 116, 116); Line $cv $GREEN 10 @(30, 50, 44, 64, 68, 36) }
    grp_workbook={ param($cv) $TEAL = C '#14B8A6'
                   $pg = New-Object Drawing.Drawing2D.GraphicsPath                       # page with a folded corner
                   $pg.AddLines([Drawing.PointF[]]@([Drawing.PointF]::new(18, 6), [Drawing.PointF]::new(88, 6), [Drawing.PointF]::new(112, 30),
                                                   [Drawing.PointF]::new(112, 122), [Drawing.PointF]::new(18, 122))); $pg.CloseFigure()
                   $cv.FillPath((New-Object Drawing.SolidBrush (C '#E5E7EB')), $pg)
                   Poly $cv (C '#9CA3AF') @(88, 6, 88, 30, 112, 30)
                   $cv.FillRectangle((New-Object Drawing.SolidBrush $TEAL), 18, 38, 94, 18)  # header row
                   foreach ($y in 74, 92, 110) { Line $cv $INK 4 @(24, $y, 106, $y) }
                   foreach ($x in 50, 80) { Line $cv $INK 4 @($x, 58, $x, 118) } }
    grp_tools  = { param($cv) $g = New-Object Drawing.SolidBrush $INK
                   for ($a = 0; $a -lt 360; $a += 45) {
                       $m = New-Object Drawing.Drawing2D.Matrix; $m.RotateAt($a, [Drawing.PointF]::new(64, 64)); $cv.Transform = $m
                       $cv.FillRectangle($g, 52, 4, 24, 30); $cv.ResetTransform() }
                   $cv.FillEllipse($g, 16, 16, 96, 96); $cv.FillEllipse((New-Object Drawing.SolidBrush $CYAN), 44, 44, 40, 40) }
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
