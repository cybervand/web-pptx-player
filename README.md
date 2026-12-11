# web-pptx-player

Plays PowerPoint slide shows (`.pptx`) in the browser: the show, not the editor. Animations,
transitions including Morph, sound and video, links, triggers, hidden slides and automatic timings
play as they do in PowerPoint. It is written in Rust and runs as WebAssembly. A page gives it the
file and the fonts, draws its pictures on a canvas, and plays its sound and video with the
browser's own `<audio>` and `<video>`.

It is built from [DeckCraft](https://github.com/storytold/deckcraft)'s document model, `.pptx`
reader, text layout, animation and renderer, without its editor (see [NOTICE](NOTICE)).

**Status:** early. It plays a full test deck correctly, but the API will still change, and the
example page and a public test deck are not in this repository yet.

## What it does

- **Draws** shapes, text (shaping, right-to-left, bullets, autofit), tables, charts, pictures
  (PNG, JPEG, GIF, WebP, TIFF, BMP, EMF/WMF and SVG), gradients, patterns and effects, on the CPU
  into an RGBA picture.
- **Plays** the slide show: click steps, triggered animations, transitions, Morph, timings and
  hyperlinks, with the same logic as DeckCraft's slide show.
- **Sound and video are not decoded in WebAssembly.** The player emits events (`play`, `toggle`,
  `stop`, with position, volume, trim, loop) and the page plays them with media elements. This
  keeps the download small and uses the browser's codecs.
- **Fonts come from the page** (`addFont`). None are compiled in, apart from a last-resort face.
- **Runs in a Web Worker** on an `OffscreenCanvas` (`drawOffscreen`), so drawing never blocks the
  page.
- **GPU mode** (`setGpu`): the page draws with WebGL2. Pictures are numbered textures, uploaded
  straight from the player's memory, and a transition comes as layers of textured triangles
  (`transition`), so the GPU composes it at full frame rate.
- **Slide-by-slide loading:** open a `.pptx` whose pictures are left out, then hand each slide's
  pictures in as they arrive (`slideMedia`, `setMedia`). A slide waits until its pictures are
  there, so it is never shown half-drawn.

**Not yet:** text inside SVG pictures (outlined lettering is drawn), animated GIFs (first frame),
moving animated shapes on the GPU (animations are drawn on the CPU, about 36–39 frames/s at
1920 px), and choosing fonts for other writing systems automatically.

## Size

About **2.8 MB gzipped** (7.2 MB unpacked) for the `.wasm` and its `.js`, with the build below.

## Layout

| Path | What |
| --- | --- |
| `player/` | The browser player (`web-pptx-player`): the show (`src/player.rs`) and the page's handle (`src/web.rs`, wasm-bindgen) |
| `crates/model` | The document model: presentations, masters, layouts, slides, shapes, text, themes |
| `crates/pptx` | `.pptx` import and export (over craft-libs' `craft-pptx`) |
| `crates/render` | The renderer (vello_cpu): fills, outlines, effects, pictures, text, tables, charts |
| `crates/text`, `crates/fonts` | Text layout and shaping; the font database |
| `crates/anim` | Show timing: animation sequences, per-shape state over time, transitions |
| `crates/geom`, `crates/color` | Geometry and preset shapes; colour and theme colours |
| `vendor/craft-libs/drawingml` | craft-libs' DrawingML crate with one fix (SVG-only pictures), until it is upstream |

## Building

Needs Docker and PowerShell 7. Nothing else is installed; Rust and Trunk run in a container.

```powershell
pwsh -File player/build.ps1          # -> dist/mixed: web-pptx-player_bg.wasm, web-pptx-player.js, manifest.json
```

The first build takes several minutes; later builds reuse the cache in Docker volumes
(`web-pptx-player-*`). Tests run natively:

```sh
cargo test --workspace
```

## Using it from a page

```js
import init, { PptxPlayer, addFont } from './web-pptx-player.js';

await init();
for (const font of fontFiles) addFont(new Uint8Array(font));   // before opening the deck
const player = new PptxPlayer(new Uint8Array(pptxBytes));
const info = JSON.parse(player.info());                          // slide size, slides, steps, fonts

function tick() {
  const now = performance.now() / 1000;
  if (player.frame(now, canvas.width)) player.draw(ctx);        // or drawOffscreen in a worker
  for (const ev of JSON.parse(player.events())) handle(ev);       // play/toggle/stop media, open links, end
  requestAnimationFrame(tick);
}
canvas.onclick = e => player.click(e.offsetX / canvas.clientWidth, e.offsetY / canvas.clientHeight, performance.now() / 1000);
document.onkeydown = e => e.key === 'ArrowRight' ? player.next(performance.now() / 1000) : null;
tick();
```

The full API is in [`player/src/web.rs`](player/src/web.rs): `status`, `prepare`, `busy`,
`size`, `next`, `prev`, `goto`, `pointer`, `mediaData`, `mediaType`, `mediaState`, and the GPU
(`setGpu`, `pictureId`, `textureSize`, `texturePtr`, `transition`) and slide-by-slide
(`slideMedia`, `setMedia`) calls. Strings carry JSON; times are seconds.

## License

MIT OR Apache-2.0, at your option. The crates from DeckCraft and craft-libs keep their authors'
copyright; see [NOTICE](NOTICE).
