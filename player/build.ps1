#Requires -Version 7
<#
.SYNOPSIS
Builds web-pptx-player for the browser, in Docker.

.DESCRIPTION
Rust and Trunk run in a container (image web-pptx-player-build, made on first use); nothing else
is installed. The source is this checkout, mounted read-write (Cargo.lock may change). The build
cache, Cargo registry and Trunk's tools live in Docker volumes (web-pptx-player-*), so a rebuild
only compiles what changed.

The release profile is tuned for download size: opt-level "z" with full LTO and one codegen
unit, except opt-level 3 for the crates that run while a deck plays (drawing, text, fonts, image
decoding, .pptx/XML reading, the show). Then wasm-opt -Oz. Measured against the plain release
profile, this was about half the size and as fast where it matters.

No fonts are compiled in (no CRAFT_FONTS_DIR): the page hands the player the fonts a deck needs
at run time (addFont).

Output: <Out> (default dist\<variant> in this checkout)
  web-pptx-player_bg.wasm, web-pptx-player.js   the player and its JavaScript glue
  worker.js, player.js, media.js, media.css      the page side (web/): the player in a Web Worker,
                                                 and sound and video with their controls
  example.html                                   a plain page that plays a .pptx you choose
  sample.html, sample/                           the sample presentation, its fonts, and a page
                                                 that plays it
  manifest.json                                  the player's file sizes, plain and gzipped, for a
                                                 page that shows download progress

  pwsh -File player/build.ps1                    # mixed: what a page serves
  pwsh -File player/build.ps1 -Variant names     # same code, no wasm-opt: keeps function names
  pwsh -File player/build.ps1 -Out C:\some\dir   # somewhere else
#>
[CmdletBinding()]
param(
    [ValidateSet('mixed', 'names')][string]$Variant = 'mixed',
    [string]$Out,
    [string]$Rust = '1.99',
    [string]$Trunk = '0.21.14',
    [int]$Jobs = 10
)
$ErrorActionPreference = 'Stop'
$Src = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if (-not $Out) { $Out = Join-Path $Src "dist\$Variant" }
New-Item -ItemType Directory -Force $Out | Out-Null
$Out = (Resolve-Path $Out).Path
$Image = "web-pptx-player-build:$Rust-$Trunk"

docker image inspect $Image *> $null
if ($LASTEXITCODE -ne 0) {
    $dockerfile = @"
FROM rust:$Rust-slim-bookworm
RUN apt-get update -qq && apt-get install -y -qq --no-install-recommends ca-certificates curl git >/dev/null && rm -rf /var/lib/apt/lists/*
RUN rustup target add wasm32-unknown-unknown
RUN curl -fsSL https://github.com/trunk-rs/trunk/releases/download/v$Trunk/trunk-x86_64-unknown-linux-musl.tar.gz | tar -xz -C /usr/local/bin trunk
"@
    $dockerfile | docker build -t $Image -
    if ($LASTEXITCODE) { throw "building $Image failed" }
}

# The crates that run while a deck plays keep full speed. Cargo only warns about a name that
# matches no package.
$hot = @('vello_cpu', 'vello_common', 'fearless_simd', 'kurbo', 'peniko', 'tiny-skia', 'tiny-skia-path',
         'harfrust', 'rustybuzz', 'skrifa', 'read-fonts', 'font-types', 'ttf-parser', 'swash',
         'zune-jpeg', 'zune-core', 'png', 'fdeflate', 'zlib-rs', 'miniz_oxide', 'flate2', 'image', 'image-webp', 'gif',
         'quick-xml', 'zip', 'unicode-bidi', 'unicode-linebreak', 'icu_segmenter',
         'web-pptx-player-render', 'web-pptx-player-text', 'web-pptx-player-anim', 'web-pptx-player-model',
         'web-pptx-player-pptx', 'web-pptx-player-fonts', 'web-pptx-player-geom', 'web-pptx-player-color',
         'craft-pptx', 'craft-drawingml', 'craft-opc', 'craft-zip', 'craft-xml', 'craft-metafile', 'web-pptx-player')
$cargoConfig = "[profile.release]`nopt-level = `"z`"`nlto = `"fat`"`ncodegen-units = 1`n" +
    (($hot | ForEach-Object { "[profile.release.package.`"$_`"]`nopt-level = 3`n" }) -join '')
$opt = if ($Variant -eq 'names') { '0' } else { 'z' }

$script = @"
set -eu
echo "`$CARGO_CONFIG_B64" | base64 -d > /usr/local/cargo/config.toml
cd /src/player
sed -e 's/data-wasm-opt="[^"]*"/data-wasm-opt="$opt"/' -e 's#rel="rust"#rel="rust" href="../src/player/Cargo.toml"#' index.html > /tmp/index.html
cp Trunk.toml /tmp/Trunk.toml
start=`$(date +%s)
CARGO_BUILD_JOBS=$Jobs trunk build --release --config /tmp/Trunk.toml --dist /tmp/dist /tmp/index.html 2>&1 | grep -v '^\s*Compiling ' | tail -n 15
echo "build took `$(( `$(date +%s) - start )) s"
cp /tmp/dist/web-pptx-player_bg.wasm /tmp/dist/web-pptx-player.js /out/
cp /src/web/worker.js /src/web/player.js /src/web/media.js /src/web/media.css /src/web/example.html /src/web/sample.html /out/
mkdir -p /out/sample/fonts && cp /src/sample/web-pptx-player-sample.pptx /out/sample/ && cp /src/sample/assets/fonts/*.ttf /out/sample/fonts/
w=`$(stat -c %s /out/web-pptx-player_bg.wasm); j=`$(stat -c %s /out/web-pptx-player.js)
wg=`$(gzip -6 -c /out/web-pptx-player_bg.wasm | wc -c); jg=`$(gzip -6 -c /out/web-pptx-player.js | wc -c)
v=`$(sed -n 's/^version = "\(.*\)"/\1/p' Cargo.toml | head -1)
printf '{"version":"%s","variant":"$Variant","files":[{"name":"web-pptx-player_bg.wasm","bytes":%s,"gzip":%s},{"name":"web-pptx-player.js","bytes":%s,"gzip":%s}]}\n' "`$v" "`$w" "`$wg" "`$j" "`$jg" > /out/manifest.json
cat /out/manifest.json
"@ -replace "`r", ''

docker run --rm `
    -e "CARGO_CONFIG_B64=$([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($cargoConfig)))" `
    -e CARGO_TARGET_DIR=/target `
    -v web-pptx-player-cargo-registry:/usr/local/cargo/registry -v web-pptx-player-cargo-git:/usr/local/cargo/git `
    -v web-pptx-player-target:/target -v web-pptx-player-trunk-cache:/root/.cache/trunk `
    -v "${Src}:/src" -v "${Out}:/out" `
    $Image bash -c $script
if ($LASTEXITCODE) { throw "build failed ($LASTEXITCODE)" }
Write-Host "Built $Variant -> $Out"
