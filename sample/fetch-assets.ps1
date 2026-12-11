#Requires -Version 7
<#
.SYNOPSIS
Downloads the open media the sample presentation uses, and prepares it (smaller pictures, a sound
excerpt, a short video clip) into sample/assets/.

.DESCRIPTION
Every file in assets/ is public domain, CC0, CC BY or under an open source licence; each folder's
README.md says where its files come from, who made them and under which licence. This script is
how they were made, so they can be checked and made again:

  assets/images/   three public-domain photos from Wikimedia Commons, at most 1600 px wide
  assets/icons/    icons from Lucide (ISC licence), coloured; build-sample.ps1 adds PNG copies
  assets/audio/    70 s of Grieg's "In the Hall of the Mountain King" (Musopen, public domain) as
                   MP3, and a short chime made here (CC0)
  assets/video/    10 s of the Big Buck Bunny trailer (Blender Foundation, CC BY 3.0) as MP4
                   (H.264 + AAC, 640 px wide), the format PowerPoint and every browser play
  assets/fonts/    open fonts for the Office fonts the deck names (SIL Open Font License)

Downloads go to a temporary folder first. Pictures, sound and video are converted with ffmpeg in
Docker (image linuxserver/ffmpeg), so nothing else is installed.

  pwsh -File sample/fetch-assets.ps1
#>
[CmdletBinding()]
param(
    [string]$LucideRef = '1.90.0',
    [string]$FontsRef = 'a47c57f4325656580517b601d8c5437812080725',   # storytold/craft-fonts
    [string]$Ffmpeg = 'linuxserver/ffmpeg:latest',
    [double]$ClipStart = 13,       # where the 10 s video clip starts in the trailer (seconds)
    [double]$MusicStart = 84,      # where the 70 s music excerpt starts (seconds)
    [double]$MusicLength = 70
)
$ErrorActionPreference = 'Stop'
$UA = 'web-pptx-player-sample-builder/0.1'
$Assets = Join-Path $PSScriptRoot 'assets'
$Work = Join-Path ([IO.Path]::GetTempPath()) ("wpp-sample-" + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Force $Work | Out-Null
foreach ($d in 'images', 'icons', 'audio', 'video', 'fonts') { New-Item -ItemType Directory -Force (Join-Path $Assets $d) | Out-Null }

function Get-File([string]$Url, [string]$Name) {
    $dest = Join-Path $Work $Name
    Invoke-WebRequest $Url -OutFile $dest -UserAgent $UA
    return $dest
}
# ffmpeg in Docker: /in is the download folder (read-only), /out is assets/.
function Invoke-Ffmpeg {
    docker run --rm -v "${Work}:/in:ro" -v "${Assets}:/out" $Ffmpeg -hide_banner -loglevel error -y @args
    if ($LASTEXITCODE) { throw "ffmpeg failed: $args" }
}
# A file's download address on Wikimedia Commons.
function Get-CommonsUrl([string]$Title) {
    $q = "https://commons.wikimedia.org/w/api.php?action=query&format=json&prop=imageinfo&iiprop=url&titles=" + [uri]::EscapeDataString($Title)
    $page = (Invoke-RestMethod $q -UserAgent $UA).query.pages.PSObject.Properties.Value | Select-Object -First 1
    if (-not $page.imageinfo) { throw "$Title is not on Wikimedia Commons" }
    return $page.imageinfo[0].url
}

# ---- Photos: public domain, from Wikimedia Commons ----
$photos = [ordered]@{
    'moraine-lake.jpg' = 'File:Moraine Lake 17092005.jpg'
    'earthrise.jpg'    = 'File:NASA-Apollo8-Dec24-Earthrise.jpg'
    'blue-marble.jpg'  = 'File:The Earth seen from Apollo 17.jpg'
}
foreach ($name in $photos.Keys) {
    $src = Get-File (Get-CommonsUrl $photos[$name]) "photo-$name"
    Invoke-Ffmpeg -i "/in/$(Split-Path $src -Leaf)" -vf "scale='min(1600,iw)':-2" '-q:v' 3 "/out/images/$name"
    Write-Host "images/$name"
}

# ---- Icons: Lucide (ISC), coloured (their stroke is currentColor, which draws black) ----
$icons = [ordered]@{ rocket = '2563EB'; headphones = '7C3AED'; film = 'E11D48'; image = '0D9488'; globe = 'F59E0B'; sparkles = '2563EB' }
foreach ($icon in $icons.Keys) {
    $svg = (Invoke-WebRequest "https://raw.githubusercontent.com/lucide-icons/lucide/$LucideRef/icons/$icon.svg" -UserAgent $UA).Content
    $svg = $svg -replace 'stroke="currentColor"', "stroke=`"#$($icons[$icon])`""
    Set-Content (Join-Path $Assets "icons/$icon.svg") $svg -Encoding utf8NoBOM -NoNewline
    Write-Host "icons/$icon.svg"
}
Invoke-WebRequest "https://raw.githubusercontent.com/lucide-icons/lucide/$LucideRef/LICENSE" -OutFile (Join-Path $Assets 'icons/LICENSE-lucide.txt') -UserAgent $UA

# ---- Music: Grieg, In the Hall of the Mountain King (Musopen Symphony Orchestra, public domain) ----
$music = Get-File (Get-CommonsUrl 'File:Musopen - In the Hall Of The Mountain King.ogg') 'mountain-king.ogg'
$fadeOut = $MusicLength - 4
Invoke-Ffmpeg -ss $MusicStart -t $MusicLength -i "/in/$(Split-Path $music -Leaf)" -af "afade=t=in:d=1,afade=t=out:st=${fadeOut}:d=4" `
    '-c:a' libmp3lame '-b:a' 112k -ar 44100 '/out/audio/mountain-king.mp3'
Write-Host 'audio/mountain-king.mp3'

# ---- A chime (made here, CC0): two soft sine tones, 1.4 s, 44.1 kHz 16-bit mono WAV ----
function New-ToneWav([string]$Path, [object[]]$Notes) {
    $rate = 44100
    $samples = [System.Collections.Generic.List[int16]]::new()
    foreach ($n in $Notes) {
        $f = [double]$n[0]; $d = [double]$n[1]; $count = [int]($rate * $d)
        for ($i = 0; $i -lt $count; $i++) {
            $t = $i / $rate
            $envelope = [Math]::Min(1.0, $t / 0.005) * [Math]::Exp(-3.0 * $t / $d)
            $v = 0.32 * $envelope * ([Math]::Sin(2 * [Math]::PI * $f * $t) +
                0.3 * [Math]::Sin(4 * [Math]::PI * $f * $t) + 0.1 * [Math]::Sin(6 * [Math]::PI * $f * $t))
            $samples.Add([int16]([Math]::Round($v * 32000)))
        }
    }
    $w = [System.IO.BinaryWriter]::new([System.IO.File]::Create($Path))
    $bytes = $samples.Count * 2
    $w.Write([Text.Encoding]::ASCII.GetBytes('RIFF')); $w.Write([int](36 + $bytes))
    $w.Write([Text.Encoding]::ASCII.GetBytes('WAVEfmt ')); $w.Write([int]16); $w.Write([int16]1)
    $w.Write([int16]1); $w.Write([int]$rate); $w.Write([int]($rate * 2)); $w.Write([int16]2); $w.Write([int16]16)
    $w.Write([Text.Encoding]::ASCII.GetBytes('data')); $w.Write([int]$bytes)
    foreach ($s in $samples) { $w.Write($s) }
    $w.Close()
}
New-ToneWav (Join-Path $Assets 'audio/chime.wav') @(@(659.25, 0.5), @(523.25, 0.9))
Write-Host 'audio/chime.wav'

# ---- Video: 10 s of the Big Buck Bunny trailer (Blender Foundation, CC BY 3.0) ----
$trailer = Get-File 'https://download.blender.org/peach/trailer/trailer_400p.ogg' 'bbb-trailer.ogg'
Invoke-Ffmpeg -ss $ClipStart -t 10 -i "/in/$(Split-Path $trailer -Leaf)" -vf 'scale=640:-2' `
    '-c:v' libx264 '-profile:v' main -preset slow -crf 27 -pix_fmt yuv420p '-c:a' aac '-b:a' 96k -movflags +faststart `
    '/out/video/big-buck-bunny-clip.mp4'
Write-Host 'video/big-buck-bunny-clip.mp4'

# ---- Fonts: open stand-ins for the Office fonts the deck names (craft-fonts, SIL OFL) ----
$fonts = @(
    'carlito/Carlito-Regular.ttf', 'carlito/Carlito-Bold.ttf', 'carlito/Carlito-Italic.ttf', 'carlito/Carlito-BoldItalic.ttf',
    'liberation-sans/LiberationSans-Regular.ttf', 'liberation-sans/LiberationSans-Bold.ttf',
    'liberation-mono/LiberationMono-Regular.ttf', 'merriweather/Merriweather-Regular.ttf',
    'noto-sans-arabic/NotoSansArabic.ttf')
$families = @()
foreach ($f in $fonts) {
    Invoke-WebRequest "https://raw.githubusercontent.com/storytold/craft-fonts/$FontsRef/fonts/$f" -OutFile (Join-Path $Assets "fonts/$(Split-Path $f -Leaf)") -UserAgent $UA
    $families += Split-Path $f -Parent
    Write-Host "fonts/$(Split-Path $f -Leaf)"
}
foreach ($fam in $families | Sort-Object -Unique) {
    Invoke-WebRequest "https://raw.githubusercontent.com/storytold/craft-fonts/$FontsRef/fonts/$fam/OFL.txt" -OutFile (Join-Path $Assets "fonts/OFL-$fam.txt") -UserAgent $UA
}

Remove-Item $Work -Recurse -Force
Get-ChildItem $Assets -Recurse -File | Where-Object Extension -ne '.md' |
    ForEach-Object { '{0,-40} {1,8:N0} kB' -f $_.FullName.Substring($Assets.Length + 1), ($_.Length / 1KB) }
