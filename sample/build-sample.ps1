#Requires -Version 7
<#
.SYNOPSIS
Builds the sample presentation (web-pptx-player-sample.pptx) from the open media in assets/, and
exports PowerPoint's own picture of every slide as the reference to compare the player with.

.DESCRIPTION
The deck exercises what a web player has to reproduce: fonts, text formatting, several writing
systems, colours and effects, pictures (photos, PNG and SVG), a table, a chart, SmartArt,
entrance / emphasis / exit / motion-path animations, paragraph builds, transitions including
Morph, sound (automatic and on click), video, links, action buttons, speaker notes and a hidden
slide. README.md says what each slide tests.

It names the usual Office fonts (Calibri, Arial, Georgia, Consolas); a page playing it hands the
player the open fonts in assets/fonts/, which stand in for them.

Needs Windows, PowerPoint (Microsoft 365) and PowerShell 7. Run fetch-assets.ps1 first.

  pwsh -File sample/build-sample.ps1

Outputs, next to this script:
  web-pptx-player-sample.pptx
  assets/icons/*.png                  PNG copies of the SVG icons, drawn by PowerPoint
  reference/slide-NN.png              PowerPoint's rendering of each slide (final state)
  build-log.txt                       what was built, and anything PowerPoint refused
#>
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'

$Assets = Join-Path $PSScriptRoot 'assets'
$RefDir = Join-Path $PSScriptRoot 'reference'
$OutFile = Join-Path $PSScriptRoot 'web-pptx-player-sample.pptx'
$LogFile = Join-Path $PSScriptRoot 'build-log.txt'
New-Item -ItemType Directory -Force $RefDir | Out-Null
$Media = @{  # (not $A: PowerShell names ignore case, and slide 8 uses $a)
    Lake = Join-Path $Assets 'images/moraine-lake.jpg'; Earthrise = Join-Path $Assets 'images/earthrise.jpg'
    Marble = Join-Path $Assets 'images/blue-marble.jpg'; Chime = Join-Path $Assets 'audio/chime.wav'
    Music = Join-Path $Assets 'audio/mountain-king.mp3'; Video = Join-Path $Assets 'video/big-buck-bunny-clip.mp4'
}
foreach ($k in @($Media.Keys)) {   # full Windows paths: PowerPoint's media insert refuses "\" and "/" mixed
    if (-not (Test-Path $Media[$k])) { throw "$($Media[$k]) is missing: run fetch-assets.ps1 first" }
    $Media[$k] = [IO.Path]::GetFullPath($Media[$k])
}
function Get-Asset([string]$rel) { [IO.Path]::GetFullPath((Join-Path $Assets $rel)) }
$IconNames = 'rocket', 'headphones', 'film', 'image', 'globe', 'sparkles'

$log = [System.Collections.Generic.List[string]]::new()
function Log([string]$m) { Write-Host $m; $log.Add($m) }
function Warn([string]$m) { Write-Warning $m; $log.Add("WARNING: $m") }

# --- PowerPoint constants (values from the PowerPoint/Office type libraries) -------------------
$msoTrue = -1; $msoFalse = 0
$Fx = @{ Fly = 2; Fade = 10; Wheel = 21; Wipe = 22; Zoom = 23; Bounce = 26; ChangeFillColor = 54
         GrowShrink = 59; Spin = 61; Teeter = 80; PathRight = 149 }
$Trig = @{ OnClick = 1; WithPrevious = 2; AfterPrevious = 3 }
$Level = @{ None = 0; FirstLevel = 2 }
$Dir = @{ Left = 4; Bottom = 11 }
$Tr = @{ Fade = 1793; WipeLeft = 2817; FadeSmoothly = 3849; PushLeft = 3853; PushUp = 3855
         VortexLeft = 3863; RippleCenter = 3867; GalleryLeft = 3880; CubeLeft = 3914
         Curtains = 3938; Fracture = 3942; Morph = 3954 }   # Morph is newer than the interop library
$TrName = @{}; $Tr.GetEnumerator() | ForEach-Object { $TrName[$_.Value] = $_.Key }
$Layout = @{ Title = 1; TitleAndContent = 2; TitleOnly = 11; Blank = 12 }   # ppLayout; works in any Office language

function C([string]$hex) {   # "RRGGBB" -> the BGR integer COM expects
    [Convert]::ToInt32($hex.Substring(0, 2), 16) + 256 * [Convert]::ToInt32($hex.Substring(2, 2), 16) +
    65536 * [Convert]::ToInt32($hex.Substring(4, 2), 16)
}
$Blue = '2563EB'; $Teal = '0D9488'; $Amber = 'F59E0B'; $Rose = 'E11D48'; $Violet = '7C3AED'; $Light = 'E2E8F0'
$Ink = '0F172A'; $Muted = '64748B'; $White = 'FFFFFF'

# --- PowerPoint ---------------------------------------------------------------------------------
$wasRunning = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
$pp = New-Object -ComObject PowerPoint.Application
trap {   # any unhandled error: log where, close what this script opened, quit PowerPoint if we started it
    Warn "stopped at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"
    if ($pres) { try { $pres.Saved = $msoTrue; $pres.Close() } catch { } }
    if (-not $wasRunning) { try { $pp.Quit() } catch { } }
    $log | Set-Content -Path $LogFile -Encoding utf8
    break
}

function Add-Text($s, [double]$l, [double]$t, [double]$w, [double]$h, [string]$text,
    [string]$font = 'Calibri', [double]$size = 20, [string]$color = $Ink) {
    $b = $s.Shapes.AddTextbox(1, $l, $t, $w, $h)
    $b.TextFrame2.WordWrap = $msoTrue
    $r = $b.TextFrame2.TextRange
    $r.Text = $text
    $r.Font.Name = $font; $r.Font.NameComplexScript = $font; $r.Font.NameFarEast = $font
    $r.Font.Size = $size; $r.Font.Fill.ForeColor.RGB = (C $color)
    return $b
}
function Add-Box($s, [int]$type, [double]$l, [double]$t, [double]$w, [double]$h, [string]$fill,
    [string]$text = '', [string]$textColor = $White, [double]$size = 16) {
    $b = $s.Shapes.AddShape($type, $l, $t, $w, $h)
    $b.Fill.Solid(); $b.Fill.ForeColor.RGB = (C $fill); $b.Line.Visible = $msoFalse
    if ($text) {
        $r = $b.TextFrame2.TextRange; $r.Text = $text
        $r.Font.Name = 'Calibri'; $r.Font.Size = $size; $r.Font.Fill.ForeColor.RGB = (C $textColor)
    }
    return $b
}
function Set-Notes($s, [string]$text) {
    try { $s.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = $text }
    catch { Warn "slide $($s.SlideIndex): speaker notes not set ($($_.Exception.Message))" }
}
function Set-Transition($s, [int]$effect, [double]$duration = 0.8) {
    try {
        $s.SlideShowTransition.EntryEffect = $effect
        $s.SlideShowTransition.Duration = $duration
        if ($s.SlideShowTransition.EntryEffect -ne $effect) { throw "PowerPoint kept $($s.SlideShowTransition.EntryEffect)" }
    } catch {
        Warn "slide $($s.SlideIndex): transition $($TrName[$effect]) refused ($($_.Exception.Message)); using FadeSmoothly"
        $s.SlideShowTransition.EntryEffect = $Tr.FadeSmoothly
    }
}
function Set-StartsWithSlide($s, $shape) {
    # PlayOnEntry only puts the media's Play effect in the click sequence; make it start with the
    # slide instead, as PowerPoint's "Start: Automatically" does.
    $seq = $s.TimeLine.MainSequence
    for ($k = 1; $k -le $seq.Count; $k++) {
        $e = $seq.Item($k)
        if ($e.Shape.Name -eq $shape.Name) { $e.Timing.TriggerType = $Trig.WithPrevious; return }
    }
    Warn "slide $($s.SlideIndex): no Play effect found for $($shape.Name)"
}
function Add-Tag($s, [string]$text) {   # what the slide tests, small, bottom left
    $null = Add-Text $s 24 508 760 22 $text 'Calibri' 10 $Muted
}
function New-Slide([int]$layout, [string]$title) {
    $s = $pres.Slides.Add($pres.Slides.Count + 1, $layout)
    if ($title) {
        if ($s.Shapes.HasTitle) { $s.Shapes.Title.TextFrame.TextRange.Text = $title }
        else { $null = Add-Text $s 40 30 880 60 $title 'Calibri Light' 36 }
    }
    return $s
}
function Get-Top($s) {   # where content can start, under the title
    if ($s.Shapes.HasTitle) { $t = $s.Shapes.Title; return [Math]::Min(170, [Math]::Max(105, $t.Top + $t.Height + 8)) }
    return 110
}
function Get-BodyPlaceholder($s) {
    foreach ($p in $s.Shapes.Placeholders) { if ($p.PlaceholderFormat.Type -in 2, 4, 7) { return $p } }   # body, subtitle, object
    return $null
}

$pres = $pp.Presentations.Add($msoTrue)
try { $pp.WindowState = 2 } catch { }   # minimised
$pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540
# The theme's fonts: Calibri Light for titles, Calibri for text (the open Carlito stands in for both).
$fs = $pres.SlideMaster.Theme.ThemeFontScheme
$fs.MajorFont.Item(1).Name = 'Calibri Light'; $fs.MinorFont.Item(1).Name = 'Calibri'
Log "New presentation, 16:9, theme fonts Calibri Light / Calibri"

# --- PNG copies of the icons, drawn by PowerPoint from the SVGs ----------------------------------
$tmp = $pres.Slides.Add(1, $Layout.Blank)
foreach ($n in $IconNames) {
    try {
        $p = $tmp.Shapes.AddPicture((Get-Asset "icons/$n.svg"), $msoFalse, $msoTrue, 10, 10, 192, 192)
        $p.Export((Get-Asset "icons/$n.png"), 2)   # ppShapeFormatPNG
        $p.Delete()
    } catch { Warn "icon $n.png not made: $($_.Exception.Message)" }
}
$tmp.Delete()
Log "Icons: $($IconNames -join ', ') (SVG, and PNG copies)"

# --- 1 Title ------------------------------------------------------------------------------------
$s = New-Slide $Layout.Title 'web-pptx-player sample'
$sub = Get-BodyPlaceholder $s
$subText = 'PowerPoint in the browser: animations, transitions, sound and video'
if ($sub) { $sub.TextFrame.TextRange.Text = $subText } else { $null = Add-Text $s 60 330 700 60 $subText }
$bg = $s.Shapes.AddPicture($Media.Lake, $msoFalse, $msoTrue, 0, 0, -1, -1)
try {   # fill the slide without stretching: the photo at the slide's width, its crop frame 16:9
    $bg.LockAspectRatio = $msoTrue; $bg.Width = 960
    $crop = $bg.PictureFormat.Crop
    $crop.ShapeWidth = 960; $crop.ShapeHeight = 540; $crop.PictureOffsetX = 0; $crop.PictureOffsetY = 0
    $bg.Left = 0; $bg.Top = 0
} catch { Warn "title photo: $($_.Exception.Message)" }
$shade = Add-Box $s 1 0 0 960 540 $Ink; $shade.Fill.Transparency = 0.5   # so white text reads on the photo
$shade.ZOrder(1); $bg.ZOrder(1)   # to the back: the photo, then the veil over it
foreach ($p in $s.Shapes.Placeholders) {
    if ($p.HasTextFrame) { $p.TextFrame.TextRange.Font.Color.RGB = (C $White); $p.ZOrder(0) }
}
$null = Add-Text $s 24 510 900 22 'Photo: Moraine Lake, Canada (Gorgo, public domain)' 'Calibri' 10 $Light
Set-Transition $s $Tr.Fade
Set-Notes $s 'The web-pptx-player sample presentation. Click through it in a slide show and compare with the player. Each slide says at the bottom what it tests and which transition it comes in with.'

# --- 2 Fonts ------------------------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Fonts'
$top = Get-Top $s
$lines = @(
    @('Calibri Light – titles in the Office theme', 'Calibri Light', $false, $false),
    @('Calibri – body text in the Office theme', 'Calibri', $false, $false),
    @('Calibri Bold and Calibri Italic', 'Calibri', $true, $false),
    @('Arial – tables and charts', 'Arial', $false, $false),
    @('Arial Bold', 'Arial', $true, $false),
    @('Georgia – a serif font', 'Georgia', $false, $false),
    @('Consolas – progress = slide / total', 'Consolas', $false, $false))
$b = Add-Text $s 40 $top 620 300 (($lines | ForEach-Object { $_[0] }) -join "`r") 'Calibri' 22
for ($i = 0; $i -lt $lines.Count; $i++) {
    $p = $b.TextFrame2.TextRange.Paragraphs($i + 1, 1)
    $p.Font.Name = $lines[$i][1]; if ($lines[$i][2]) { $p.Font.Bold = $msoTrue }
    $p.ParagraphFormat.SpaceAfter = 4
}
$it = $b.TextFrame2.TextRange.Paragraphs(3, 1); $k = $it.Text.IndexOf('Calibri Italic')
if ($k -ge 0) { $c = $it.Characters($k + 1, 14); $c.Font.Bold = $msoFalse; $c.Font.Italic = $msoTrue }
# (Curly quotes end a string in PowerShell, so this one is put together from parts.)
$quotes = 'Ææ Øø Åå' + "`r" + '«Quote» ' + [char]0x201C + 'Quote' + [char]0x201D + "`r" + '1 234.50 €'
$null = Add-Text $s 690 ($top + 20) 250 300 $quotes 'Calibri' 34 $Blue
Add-Tag $s 'Tests: the Office fonts by name (open stand-ins: Carlito, Liberation, Merriweather), bold and italic, accents, quotes · Transition in: Push'
Set-Transition $s $Tr.PushLeft
Set-Notes $s 'Check: each line is in its own font. Calibri Light is thinner than Calibri. Georgia has serifs, Consolas is monospaced.'

# --- 3 Text formatting and lists ----------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Text formatting and lists'
$top = Get-Top $s
$paras = @('Bold, italic, underlined, struck through and coloured text',
    'Water is H2O, the room is 25 m2.',
    'Spaced out letters',
    'Wavy underline and highlighted text',
    'Centred paragraph',
    'Right-aligned paragraph')
$b = Add-Text $s 40 $top 440 250 ($paras -join "`r") 'Calibri' 20
$r = $b.TextFrame2.TextRange; $all = $r.Text
function Mark([string]$word, [scriptblock]$apply, [int]$from = 0) {
    $i = $all.IndexOf($word, $from); if ($i -lt 0) { Warn "text '$word' not found"; return }
    & $apply $r.Characters($i + 1, $word.Length)
}
Mark 'Bold' { param($c) $c.Font.Bold = $msoTrue }
Mark 'italic' { param($c) $c.Font.Italic = $msoTrue }
Mark 'underlined' { param($c) $c.Font.UnderlineStyle = 2 }
Mark 'struck through' { param($c) $c.Font.Strike = 1 }
Mark 'coloured' { param($c) $c.Font.Fill.ForeColor.RGB = (C $Rose) }
Mark '2' { param($c) $c.Font.Subscript = $msoTrue } ($all.IndexOf('H2O'))
Mark '2' { param($c) $c.Font.Superscript = $msoTrue } ($all.IndexOf('m2'))
Mark 'Spaced out letters' { param($c) $c.Font.Spacing = 6 }
Mark 'Wavy underline' { param($c) $c.Font.UnderlineStyle = 15 }
try { Mark 'highlighted text' { param($c) $c.Font.Highlight.RGB = (C 'FDE68A') } } catch { Warn "highlight not set: $($_.Exception.Message)" }
$r.Paragraphs(5, 1).ParagraphFormat.Alignment = 2
$r.Paragraphs(6, 1).ParagraphFormat.Alignment = 3
$list = @(@('Open the presentation', 1), @('Every slide is a step', 1), @('A click can be one animation', 2),
    @('Progress fills up', 2), @('Reach the end', 1))
$b = Add-Text $s 510 $top 420 220 (($list | ForEach-Object { $_[0] }) -join "`r") 'Calibri' 20
for ($i = 0; $i -lt $list.Count; $i++) {
    $p = $b.TextFrame2.TextRange.Paragraphs($i + 1, 1); $pf = $p.ParagraphFormat
    $pf.IndentLevel = $list[$i][1]; $pf.Bullet.Visible = $msoTrue
    if ($list[$i][1] -eq 1) { $pf.Bullet.Type = 2; $pf.Bullet.Style = 3; $pf.LeftIndent = 26; $pf.FirstLineIndent = -26 }
    else { $pf.Bullet.Type = 1; $pf.Bullet.Character = 8226; $pf.LeftIndent = 52; $pf.FirstLineIndent = -18; $p.Font.Size = 18 }
}
$w = Add-Text $s 60 ($top + 250) 520 80 'SAMPLE' 'Calibri' 60
$w.TextFrame2.TextRange.Font.Bold = $msoTrue
$f = $w.TextFrame2.TextRange.Font
$f.Fill.TwoColorGradient(1, 1); $f.Fill.ForeColor.RGB = (C $Blue); $f.Fill.BackColor.RGB = (C $Violet)
$f.Line.Visible = $msoTrue; $f.Line.ForeColor.RGB = (C $Ink); $f.Line.Weight = 0.75
$f.Shadow.Visible = $msoTrue; $f.Shadow.OffsetX = 3; $f.Shadow.OffsetY = 3; $f.Shadow.Blur = 4
$f.Shadow.ForeColor.RGB = (C '808080'); $f.Shadow.Transparency = 0.4
$w.Rotation = -6
$vt = Add-Text $s 880 ($top + 170) 50 180 'Vertical' 'Calibri' 18 $Teal
$vt.TextFrame2.Orientation = 2; $vt.TextFrame2.WordWrap = $msoFalse
Add-Tag $s 'Tests: bold/italic/underline/strike-through, subscript/superscript, spacing, highlight, alignment, numbered lists with levels, gradient, outline and shadow text, rotated and vertical text · Transition in: Wipe'
Set-Transition $s $Tr.WipeLeft
Set-Notes $s 'Check: H₂O has a lowered 2, m² a raised 2. The list is numbered 1–3 with bullets on level 2. SAMPLE has a blue-to-violet gradient, a thin outline and a shadow, and is tilted a little. "Vertical" runs from bottom to top.'

# --- 4 Writing systems --------------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Languages and writing systems'
$top = Get-Top $s
$rows = @(
    @('English', 'Calibri', 'The quick brown fox jumps over the lazy dog', $false),
    @('Norwegian', 'Calibri', 'Blåbærsyltetøy, ærfugl og øl', $false),
    @('Northern Sámi', 'Calibri', 'Bures boahtin! á č đ ŋ š ŧ ž', $false),
    @('Polish', 'Calibri', 'Zażółć gęślą jaźń', $false),
    @('German', 'Calibri', 'Grüß Gott! Äpfel, Öl, Straße', $false),
    @('Vietnamese', 'Calibri', 'Chào mừng bạn!', $false),
    @('Ukrainian', 'Calibri', 'Ласкаво просимо!', $false),
    @('Greek', 'Calibri', 'Καλώς ήρθατε!', $false),
    @('Arabic', 'Arial', 'أهلاً وسهلاً', $true),
    @('Hebrew', 'Arial', 'ברוכים הבאים', $true),
    @('Mixed direction', 'Arial', 'Course 3 is «الخصوصية» (2026)', $false))
$perCol = 6
$rowH = [Math]::Floor((500 - $top) / $perCol)
for ($i = 0; $i -lt $rows.Count; $i++) {
    $col = [Math]::Floor($i / $perCol); $row = $i % $perCol
    $x = 40 + 460 * $col; $y = $top + $row * $rowH
    $null = Add-Text $s $x ($y + 5) 120 24 $rows[$i][0] 'Calibri' 12 $Muted
    $t = Add-Text $s ($x + 120) $y 320 30 $rows[$i][2] $rows[$i][1] 20
    if ($rows[$i][3]) { $t.TextFrame2.TextRange.ParagraphFormat.TextDirection = 2; $t.TextFrame2.TextRange.ParagraphFormat.Alignment = 3 }
}
Add-Tag $s 'Tests: Latin letters with accents, Sámi, Vietnamese, Cyrillic, Greek, Arabic and Hebrew (right to left), mixed direction · Transition in: Fade smoothly'
Set-Transition $s $Tr.FadeSmoothly
Set-Notes $s 'Check: no boxes or question marks. Arabic and Hebrew are right-aligned and read from the right. Vietnamese has two accents on one letter.'

# --- 5 Colours and fills ------------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Colours and fills'
$top = Get-Top $s
$sw = @(@($Blue, 'Blue'), @($Teal, 'Teal'), @($Amber, 'Amber'), @($Rose, 'Rose'), @($Violet, 'Violet'), @($Ink, 'Near black'))
for ($i = 0; $i -lt $sw.Count; $i++) {
    $x = 40 + $i * 150
    $null = Add-Box $s 5 $x $top 130 56 $sw[$i][0]
    $null = Add-Text $s $x ($top + 58) 140 20 "$($sw[$i][1]) #$($sw[$i][0])" 'Calibri' 11 $Muted
}
$y2 = $top + 95
$g = Add-Box $s 1 40 $y2 200 100 $Blue; $g.Fill.TwoColorGradient(1, 1); $g.Fill.ForeColor.RGB = (C $Blue); $g.Fill.BackColor.RGB = (C $Violet)
$null = Add-Text $s 40 ($y2 + 102) 200 20 'Linear gradient' 'Calibri' 11 $Muted
$g = Add-Box $s 1 260 $y2 200 100 $Amber; $g.Fill.TwoColorGradient(7, 1); $g.Fill.ForeColor.RGB = (C $Amber); $g.Fill.BackColor.RGB = (C $Rose)
$null = Add-Text $s 260 ($y2 + 102) 200 20 'Radial gradient' 'Calibri' 11 $Muted
foreach ($c in @(@($Rose, 500, 0), @($Blue, 560, 0), @($Teal, 530, 45))) {
    $o = Add-Box $s 9 $c[1] ($y2 + $c[2] - 10) 100 100 $c[0]; $o.Fill.Transparency = 0.35
}
$null = Add-Text $s 500 ($y2 + 140) 200 20 'Transparency 35 %' 'Calibri' 11 $Muted
$y3 = $y2 + 175
$e = Add-Box $s 5 40 $y3 150 70 $White 'Shadow' $Ink 14; $e.Line.Visible = $msoTrue; $e.Line.ForeColor.RGB = (C $Light)
$e.Shadow.Visible = $msoTrue; $e.Shadow.OffsetX = 6; $e.Shadow.OffsetY = 6; $e.Shadow.Blur = 8; $e.Shadow.ForeColor.RGB = (C '808080'); $e.Shadow.Transparency = 0.5
$e = Add-Box $s 5 220 $y3 150 70 $Teal 'Glow' $White 14
try { $e.Glow.Radius = 12; $e.Glow.Color.RGB = (C $Amber) } catch { Warn "glow: $($_.Exception.Message)" }
$e = Add-Box $s 5 400 $y3 150 70 $Blue 'Soft edges' $White 14
try { $e.SoftEdge.Radius = 10 } catch { Warn "soft edges: $($_.Exception.Message)" }
$e = Add-Box $s 1 580 $y3 150 70 $White 'Dashed outline' $Rose 14
$e.Line.Visible = $msoTrue; $e.Line.ForeColor.RGB = (C $Rose); $e.Line.Weight = 4; $e.Line.DashStyle = 4
$e = Add-Box $s 5 760 $y3 150 70 $Violet '3D bevel' $White 14
try { $e.ThreeD.BevelTopType = 3; $e.ThreeD.BevelTopDepth = 6; $e.ThreeD.BevelTopInset = 8 } catch { Warn "bevel: $($_.Exception.Message)" }
Add-Tag $s 'Tests: exact colours, linear and radial gradients, transparency, shadow, glow, soft edges, dashed outline, 3D bevel · Transition in: Ripple'
Set-Transition $s $Tr.RippleCenter
Set-Notes $s 'Check: the colours match their hex codes. The three circles overlap and blend where they meet. Shadow, glow, soft edges and bevel are visible.'

# --- 6 Pictures, icons, table -------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Pictures, icons and a table'
$top = Get-Top $s
for ($i = 0; $i -lt 4; $i++) {
    $png = Get-Asset "icons/$($IconNames[$i]).png"
    if (-not (Test-Path $png)) { continue }
    $p = $s.Shapes.AddPicture($png, $msoFalse, $msoTrue, 40 + $i * 85, $top, -1, -1)
    $p.LockAspectRatio = $msoTrue; $p.Width = 64
}
foreach ($k in 4, 5) {
    try {
        $p = $s.Shapes.AddPicture((Get-Asset "icons/$($IconNames[$k]).svg"), $msoFalse, $msoTrue, 40 + $k * 85, $top, 64, 64)
    } catch { Warn "SVG $($IconNames[$k]) not inserted: $($_.Exception.Message)" }
}
$null = Add-Text $s 40 ($top + 75) 520 20 'Icons: four PNG (transparent), two SVG (vector)' 'Calibri' 11 $Muted
$y = $top + 110
$p = $s.Shapes.AddPicture($Media.Lake, $msoFalse, $msoTrue, 40, $y, -1, -1); $p.LockAspectRatio = $msoTrue; $p.Height = 130
$c = $s.Shapes.AddPicture($Media.Earthrise, $msoFalse, $msoTrue, 240, $y, -1, -1); $c.LockAspectRatio = $msoTrue; $c.Height = 130
try { $c.AutoShapeType = 9 } catch { Warn "circle crop: $($_.Exception.Message)" }   # the square photo in an oval: a circle
$t = $s.Shapes.AddPicture($Media.Marble, $msoFalse, $msoTrue, 400, $y + 5, -1, -1); $t.LockAspectRatio = $msoTrue; $t.Height = 120; $t.Rotation = 8
$null = Add-Text $s 40 ($y + 135) 520 34 "Photos (JPEG): as they are, cropped to a circle, rotated`rNASA, Gorgo (public domain)" 'Calibri' 11 $Muted
$tb = $s.Shapes.AddTable(4, 3, 600, $top, 320, 150)
$cells = @(@('Planet', 'Moons', 'Day (hours)'), @('Earth', '1', '24'), @('Mars', '2', '25'), @('Jupiter', '95', '10'))
for ($rr = 1; $rr -le 4; $rr++) {
    for ($cc = 1; $cc -le 3; $cc++) {
        $cell = $tb.Table.Cell($rr, $cc)
        $tr2 = $cell.Shape.TextFrame.TextRange; $tr2.Text = $cells[$rr - 1][$cc - 1]; $tr2.Font.Name = 'Arial'; $tr2.Font.Size = 13
        if ($rr -eq 1) { $cell.Shape.Fill.Solid(); $cell.Shape.Fill.ForeColor.RGB = (C $Blue); $tr2.Font.Color.RGB = (C $White); $tr2.Font.Bold = $msoTrue }
        else { $cell.Shape.Fill.Solid(); $cell.Shape.Fill.ForeColor.RGB = (C ($(if ($rr % 2) { 'F1F5F9' } else { 'FFFFFF' }))); $tr2.Font.Color.RGB = (C $Ink) }
        if ($cc -gt 1) { $tr2.ParagraphFormat.Alignment = 3 }
    }
}
Add-Tag $s 'Tests: PNG with transparency, SVG, JPEG, crop to a circle, rotation, a table with a coloured header row · Transition in: Gallery'
Set-Transition $s $Tr.GalleryLeft
Set-Notes $s 'Check: the SVG icons are sharp (vector). The Earthrise photo is cropped to a circle. The table has a blue header row with white text and right-aligned numbers.'

# --- 7 Chart and SmartArt -----------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Chart and SmartArt'
$top = Get-Top $s
$step = 'add'
try {   # COM objects are read into variables before setting their properties: PowerShell can't
        # assign through a parameterised member such as SeriesCollection(1)
    $ch = $s.Shapes.AddChart2(-1, 51, 40, $top, 430, 330, $true)
    if (-not $ch) { throw 'AddChart2 returned nothing' }
    $chart = $ch.Chart
    $step = 'open data'; $cd = $chart.ChartData; $cd.Activate()
    $wb = $null   # Excel opens the chart's data sheet in the background; wait for it
    for ($k = 0; $k -lt 60 -and -not $wb; $k++) { try { $wb = $cd.Workbook } catch { }; if (-not $wb) { Start-Sleep -Milliseconds 250 } }
    if (-not $wb) { throw 'the chart data sheet did not open in Excel' }
    try { $xl = $wb.Application; $xl.WindowState = -4140 } catch { }
    $step = 'fill data'; $ws = $wb.Worksheets.Item(1)
    $lo = $ws.ListObjects.Item(1); $null = $lo.Resize($ws.Range('A1:B5'))
    $data = @(@('', 'Visitors'), @('Spring', 41), @('Summer', 63), @('Autumn', 27), @('Winter', 12))
    for ($rr = 0; $rr -lt 5; $rr++) {
        for ($cc = 0; $cc -lt 2; $cc++) {   # text and numbers through separate assignments: PowerShell's
            $cell = $ws.Cells.Item($rr + 1, $cc + 1); $val = $data[$rr][$cc]   # COM binder remembers the first type
            if ($val -is [string]) { $cell.Value2 = [string]$val } else { $cell.Value2 = [double]$val }
        }
    }
    $null = $ws.Range('C1:D5').ClearContents()
    $step = 'source'
    $chart.SetSourceData("='$($ws.Name)'!`$A`$1:`$B`$5"); $chart.Refresh()
    $null = $wb.Close()
    $step = 'series'
    while ($chart.SeriesCollection().Count -gt 1) { $last = $chart.SeriesCollection($chart.SeriesCollection().Count); $null = $last.Delete() }
    $step = 'format'
    $chart.HasTitle = $true; $ct = $chart.ChartTitle; $ct.Text = 'Visitors per season'
    $ser = $chart.SeriesCollection(1); $fill = $ser.Format.Fill; $fill.ForeColor.RGB = (C $Teal)
    $chart.HasLegend = $false
} catch { Warn "chart not finished (step: $step): $($_.Exception.Message)" }
try {
    $sal = $null; foreach ($l in $pp.SmartArtLayouts) { if ($l.Id -like '*layout/process1') { $sal = $l; break } }
    if (-not $sal) { throw 'the Basic Process layout was not found' }
    $sa = $null   # PowerPoint sometimes refuses right after the chart's Excel closes: try again
    for ($k = 1; $k -le 5 -and -not $sa; $k++) {
        try { $sa = $s.Shapes.AddSmartArt($sal, 500, $top + 60, 420, 200) } catch { if ($k -eq 5) { throw }; Start-Sleep -Seconds 1 }
    }
    $steps = @('Open', 'Play', 'Finish')
    while ($sa.SmartArt.AllNodes.Count -lt 3) { $null = $sa.SmartArt.AllNodes.Add() }
    for ($i = 1; $i -le 3; $i++) { $sa.SmartArt.AllNodes.Item($i).TextFrame2.TextRange.Text = $steps[$i - 1] }
} catch { Warn "SmartArt not made: $($_.Exception.Message)" }
Add-Tag $s 'Tests: a column chart (its Excel data in the file), a SmartArt process · Transition in: Cube'
Set-Transition $s $Tr.CubeLeft
Set-Notes $s 'Check: the chart has four teal columns (41, 63, 27, 12) and a title. The SmartArt shows three steps with arrows: Open → Play → Finish.'

# --- 8 Animations: entrance, emphasis, exit, motion ---------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Animations: entrance, emphasis and exit'
$top = Get-Top $s
$seq = $s.TimeLine.MainSequence
$a = Add-Box $s 5 40 $top 300 56 $Blue '1 · Fades in (click)'
$e = $seq.AddEffect($a, $Fx.Fade, 0, $Trig.OnClick); $e.Timing.Duration = 0.6
$a = Add-Box $s 5 40 ($top + 70) 300 56 $Blue '2 · Flies in from the left (click)'
$e = $seq.AddEffect($a, $Fx.Fly, 0, $Trig.OnClick); $e.EffectParameters.Direction = $Dir.Left; $e.Timing.Duration = 0.6
$a = Add-Box $s 5 40 ($top + 140) 300 56 $Blue '3 · Zooms in 0.5 s after 2'
$e = $seq.AddEffect($a, $Fx.Zoom, 0, $Trig.AfterPrevious); $e.Timing.TriggerDelayTime = 0.5; $e.Timing.Duration = 0.6
$a = Add-Box $s 92 400 $top 120 120 $Amber '4' $Ink 28
$e = $seq.AddEffect($a, $Fx.GrowShrink, 0, $Trig.OnClick); $e.Timing.Duration = 0.8
$a = Add-Box $s 172 560 $top 120 120 $Teal '5' $White 28
$e = $seq.AddEffect($a, $Fx.Spin, 0, $Trig.OnClick); $e.Timing.Duration = 1.0
$a = Add-Box $s 9 400 ($top + 170) 70 70 $Rose '6' $White 22
$e = $seq.AddEffect($a, $Fx.PathRight, 0, $Trig.OnClick); $e.Timing.Duration = 1.2
$a = Add-Text $s 720 $top 220 60 '7 · Disappears (click)' 'Calibri' 20 $Ink
$e = $seq.AddEffect($a, $Fx.Fade, 0, $Trig.OnClick); $e.Exit = $msoTrue; $e.Timing.Duration = 0.6
$a = Add-Box $s 5 720 ($top + 90) 220 56 $Rose '8 · Changes colour with 7'
$e = $seq.AddEffect($a, $Fx.ChangeFillColor, 0, $Trig.WithPrevious); $e.EffectParameters.Color2.RGB = (C $Teal); $e.Timing.Duration = 0.6
$null = Add-Text $s 40 ($top + 260) 880 30 'Six clicks: 1 · 2 (3 follows by itself) · 4 · 5 · 6 · 7 (8 changes colour at the same time)' 'Calibri' 16 $Muted
Add-Tag $s 'Tests: entrance (fade, fly, zoom with a delay), emphasis (grow, spin), motion path, exit, colour change · Transition in: Curtains'
Set-Transition $s $Tr.Curtains
Set-Notes $s 'Click by click: (1) box 1 fades in. (2) box 2 flies in from the left, and 0.5 s later box 3 zooms in by itself. (3) the star grows. (4) the gear spins once. (5) the circle moves to the right. (6) text 7 fades out, and box 8 turns from rose to teal at the same time. Click 7 goes to the next slide.'

# --- 9 Animations: paragraph builds -------------------------------------------------------------
$s = New-Slide $Layout.TitleAndContent 'Animations: point by point'
$body = Get-BodyPlaceholder $s
$points = 'Presentations come from PowerPoint', 'One slide is one step', 'Animations can take several clicks', 'The page can follow every step'
if ($body) { $body.TextFrame.TextRange.Text = $points -join "`r"; $body.TextFrame.TextRange.Font.Size = 26; $body.Width = 560 }
else { $body = Add-Text $s 60 (Get-Top $s) 560 260 ($points -join "`r") 'Calibri' 24 }
$null = $s.TimeLine.MainSequence.AddEffect($body, $Fx.Fly, $Level.FirstLevel, $Trig.OnClick)
try { foreach ($x in $s.TimeLine.MainSequence) { if ($x.Shape.Name -eq $body.Name) { $x.EffectParameters.Direction = $Dir.Bottom; $x.Timing.Duration = 0.5 } } } catch { }
$ic = $s.Shapes.AddPicture((Get-Asset 'icons/rocket.svg'), $msoFalse, $msoTrue, 720, 200, 150, 150)
$e = $s.TimeLine.MainSequence.AddEffect($ic, $Fx.Teeter, 0, $Trig.OnClick); $e.Timing.Duration = 1.0
Add-Tag $s 'Tests: a bulleted list that comes in one point per click, emphasis on an SVG picture · Transition in: Fracture'
Set-Transition $s $Tr.Fracture
Set-Notes $s 'Click by click: points 1, 2, 3 and 4 fly in from the bottom, one per click. Click 5: the rocket teeters. Click 6 moves on. One slide, five clicks.'

# --- 10 + 11 Morph ------------------------------------------------------------------------------
$morph = @(
    @{ Title = 'Transition: Morph (1 of 2)'; Circle = @(80, 200, 120, $Rose); Box = @(300, 380, 220, 60, $Teal, 'Progress 40 %', $White); Text = @(80, 130, 22) },
    @{ Title = 'Transition: Morph (2 of 2)'; Circle = @(650, 150, 240, $Blue); Box = @(80, 220, 440, 100, $Violet, 'Progress 100 %', $White); Text = @(80, 400, 30) })
foreach ($m in $morph) {
    $s = New-Slide $Layout.TitleOnly $m.Title
    $c = Add-Box $s 9 $m.Circle[0] $m.Circle[1] $m.Circle[2] $m.Circle[2] $m.Circle[3]; $c.Name = '!!Circle'
    $bx = Add-Box $s 5 $m.Box[0] $m.Box[1] $m.Box[2] $m.Box[3] $m.Box[4] $m.Box[5] $m.Box[6] 22; $bx.Name = '!!Box'
    $t = Add-Text $s $m.Text[0] $m.Text[1] 500 40 'Morph moves, resizes and recolours' 'Calibri' $m.Text[2]; $t.Name = '!!Text'
    Add-Tag $s ('Tests: Morph between slides 10 and 11 (shapes with the same names) · Transition in: ' + $(if ($m.Title -like '*1 of 2*') { 'Fade' } else { 'Morph' }))
    if ($m.Title -like '*1 of 2*') { Set-Transition $s $Tr.Fade } else { Set-Transition $s $Tr.Morph 1.5 }
}
Set-Notes $pres.Slides.Item($pres.Slides.Count - 1) 'Starting point for Morph: a small rose circle on the left, a teal box at the bottom.'
Set-Notes $pres.Slides.Item($pres.Slides.Count) 'Check: with Morph the circle glides right, grows and turns blue. The box moves up, grows and turns violet, and the text moves down and grows. Without Morph everything just jumps.'

# --- 12 Sound -----------------------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Sound'
$top = Get-Top $s
$au = $s.Shapes.AddMediaObject2($Media.Chime, $msoFalse, $msoTrue, 80, $top + 30)
$au.AnimationSettings.PlaySettings.PlayOnEntry = $msoTrue
$au.AnimationSettings.PlaySettings.HideWhileNotPlaying = $msoFalse
Set-StartsWithSlide $s $au
$null = Add-Text $s 160 ($top + 34) 740 40 'A chime: starts automatically when the slide loads (1.4 s)' 'Calibri' 22
$au = $s.Shapes.AddMediaObject2($Media.Music, $msoFalse, $msoTrue, 80, $top + 150)
$au.AnimationSettings.PlaySettings.PlayOnEntry = $msoFalse
$null = Add-Text $s 160 ($top + 146) 740 70 "Music: click the speaker to play (1:10)`rGrieg, In the Hall of the Mountain King · Musopen Symphony Orchestra (public domain)" 'Calibri' 22
$cap = $s.Shapes.Item($s.Shapes.Count).TextFrame2.TextRange.Paragraphs(2, 1); $cap.Font.Size = 14; $cap.Font.Fill.ForeColor.RGB = (C $Muted)
Add-Tag $s 'Tests: a sound that starts automatically, a sound started by clicking its icon, sound icons · Transition in: Vortex'
Set-Transition $s $Tr.VortexLeft
Set-Notes $s 'Check: a ding-dong plays as soon as the slide appears. The music only starts when you click the lower speaker icon. Browsers only allow sound after the person has clicked on the page.'

# --- 13 Video -----------------------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Video'
$top = Get-Top $s
$vid = $s.Shapes.AddMediaObject2($Media.Video, $msoFalse, $msoTrue, 210, $top, 540, 300)
$vid.AnimationSettings.PlaySettings.PlayOnEntry = $msoTrue
Set-StartsWithSlide $s $vid
try { $vid.MediaFormat.SetDisplayPicture(3500) } catch { Warn "video poster frame: $($_.Exception.Message)" }
$null = Add-Text $s 210 ($top + 306) 540 40 "Starts automatically: 10 s of Big Buck Bunny, with sound`r(c) copyright 2008, Blender Foundation · www.bigbuckbunny.org · CC BY 3.0" 'Calibri' 14 $Muted
Add-Tag $s 'Tests: an embedded MP4 (H.264 + AAC) that starts automatically, with sound, and its poster frame · Transition in: Fade'
Set-Transition $s $Tr.Fade
Set-Notes $s 'Check: the video starts automatically and has sound. Before it starts, a still from the video shows.'

# --- 14 Links and buttons -----------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'Links and buttons'
$top = Get-Top $s
$lt = Add-Text $s 60 $top 820 100 "A web link: www.example.com`rA link to another slide: back to the languages" 'Calibri' 24
$r = $lt.TextFrame.TextRange
$ext = $r.Find('www.example.com')   # Find returns the whole run; Characters(start, length) linked one letter
$click = $ext.ActionSettings.Item(1); $hl = $click.Hyperlink; $hl.Address = 'https://www.example.com/'
$target = $pres.Slides.Item(4)
$int = $r.Find('back to the languages')
$click = $int.ActionSettings.Item(1); $hl = $click.Hyperlink
$hl.SubAddress = "$($target.SlideID),$($target.SlideIndex),Languages and writing systems"
$bk = $s.Shapes.AddShape(129, 60, $top + 150, 80, 56); $click = $bk.ActionSettings.Item(1); $click.Action = 2
$fw = $s.Shapes.AddShape(130, 160, $top + 150, 80, 56); $click = $fw.ActionSettings.Item(1); $click.Action = 1
foreach ($btn in $bk, $fw) { $btn.Fill.ForeColor.RGB = (C $Blue) }
$null = Add-Text $s 260 ($top + 162) 500 30 'Action buttons: previous and next slide' 'Calibri' 18 $Muted
Add-Tag $s 'Tests: a link to a web page, a link to another slide, action buttons · Transition in: Push up'
Set-Transition $s $Tr.PushUp
Set-Notes $s 'Check: "www.example.com" opens that page. The second link jumps to slide 4. The buttons go to the previous and next slide.'

# --- 15 Hidden slide ----------------------------------------------------------------------------
$s = New-Slide $Layout.TitleOnly 'A hidden slide'
$null = Add-Text $s 60 (Get-Top $s) 820 80 'This slide is hidden in PowerPoint and must not be shown.' 'Calibri' 24 $Rose
$s.SlideShowTransition.Hidden = $msoTrue
Add-Tag $s 'Tests: a hidden slide'
Set-Notes $s 'Hidden slide. If the player shows it, or counts it in its progress, that is a bug.'

# --- 16 End -------------------------------------------------------------------------------------
$s = New-Slide $Layout.Blank $null
$end = Add-Text $s 60 170 840 80 'The end' 'Calibri Light' 54 $Blue
$end.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
$cr = Add-Text $s 120 300 720 120 ("Photos: Moraine Lake (Gorgo), Earthrise and The Blue Marble (NASA), public domain.`r" +
    "Music: Grieg, In the Hall of the Mountain King, Musopen Symphony Orchestra, public domain.`r" +
    "Video: Big Buck Bunny, (c) 2008 Blender Foundation, CC BY 3.0.`rIcons: Lucide (ISC). Fonts: SIL Open Font License.") 'Calibri' 14 $Muted
$cr.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
Set-Transition $s $Tr.Fade
Set-Notes $s 'Last slide. The progress should now be 100 %, with 15 visible slides (the hidden one does not count).'

# --- Tidy, save, export -------------------------------------------------------------------------
foreach ($sl in $pres.Slides) {
    for ($i = $sl.Shapes.Count; $i -ge 1; $i--) {
        $sh = $sl.Shapes.Item($i)
        if ($sh.Type -eq 14 -and $sh.HasTextFrame -and -not $sh.TextFrame.HasText) { $sh.Delete() }   # empty placeholders
    }
}
# No personal details in the file: PowerPoint otherwise writes the Office user's name as its
# author and last editor.
$pres.RemovePersonalInformation = $msoTrue
if (Test-Path $OutFile) { Remove-Item $OutFile }
$pres.SaveAs($OutFile, 24)
Log ("Deck: web-pptx-player-sample.pptx, {0} slides ({1} hidden), {2:N1} MB" -f $pres.Slides.Count,
    @($pres.Slides | Where-Object { $_.SlideShowTransition.Hidden -eq $msoTrue }).Count, ((Get-Item $OutFile).Length / 1MB))
Get-ChildItem $RefDir -Filter 'slide-*.png' | Remove-Item
foreach ($sl in $pres.Slides) { $sl.Export((Join-Path $RefDir ('slide-{0:D2}.png' -f $sl.SlideIndex)), 'PNG', 1920, 1080) }
Log "Reference pictures: reference\slide-01.png … slide-$('{0:D2}' -f $pres.Slides.Count).png (1920 × 1080)"
foreach ($sl in $pres.Slides) {
    $t = $(if ($sl.Shapes.HasTitle) { $sl.Shapes.Title.TextFrame.TextRange.Text } else { '(no title)' })
    Log ("  {0,2}  {1,-45} transition: {2,-13} animations: {3,2}{4}" -f $sl.SlideIndex, $t, $TrName[[int]$sl.SlideShowTransition.EntryEffect],
        $sl.TimeLine.MainSequence.Count, $(if ($sl.SlideShowTransition.Hidden -eq $msoTrue) { '  (hidden)' } else { '' }))
}
$pres.Close()
if (-not $wasRunning) { $pp.Quit() }
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
$log | Set-Content -Path $LogFile -Encoding utf8
Log "Done. Log: build-log.txt"
