# web-pptx-player

**Play PowerPoint presentations in a web browser.**

web-pptx-player opens a `.pptx` file and plays it like PowerPoint's slide show: slide by slide,
with animations, transitions, sound and video. It only plays presentations; it can't edit them.

It is written in Rust and runs in the browser as WebAssembly. No plugin is needed, and nothing is
converted on a server.

> **Status: early.** It plays our full test presentation correctly, but the API will still
> change. An example page and a test presentation are not in the repository yet.

## What it can do

- **Slides:** shapes, text, tables, charts, gradients, shadows and other effects, and pictures
  (PNG, JPEG, GIF, WebP, TIFF, BMP, EMF, WMF and SVG).
- **Slide show:** clicks, animations, triggers, transitions (Morph included), automatic timings,
  hyperlinks and hidden slides.
- **Sound and video:** played by the browser's own `<audio>` and `<video>` elements. The player
  tells your page what to play, where on the slide, and how (volume, loop, trimming).
- **Fonts:** your page provides the font files the presentation uses. None are built in, apart
  from one fallback.
- **Smooth playback:**
  - it can run in a Web Worker, so it never blocks your page;
  - transitions can be drawn with WebGL2.
- **Fast start:** it can open a presentation without its pictures, then take each slide's
  pictures as they download.

**Not supported yet:**

- text inside SVG pictures (text converted to outlines works);
- moving GIFs (only the first frame is shown);
- picking fonts for other writing systems by itself (your page has to provide them).

**Size:** about 2.8 MB to download (gzipped).

## How it works

1. Your page loads the player and gives it the `.pptx` file and the fonts.
2. On every animation frame, your page asks the player for the next picture and draws it on a
   `<canvas>`.
3. Clicks and key presses go to the player, which works out what happens next, just as PowerPoint
   would.
4. When something has to happen outside the canvas, the player reports an event and your page
   handles it:
   - a sound or video to play or stop;
   - a web link to open;
   - the end of the presentation.

## Using it in a page

```js
import init, { PptxPlayer, addFont } from './web-pptx-player.js';

const load = async url => new Uint8Array(await (await fetch(url)).arrayBuffer());

await init();                                       // loads web-pptx-player_bg.wasm
addFont(await load('fonts/Carlito-Regular.ttf'));   // fonts first, then the presentation
const player = new PptxPlayer(await load('presentation.pptx'));

const canvas = document.querySelector('canvas');
const ctx = canvas.getContext('2d');
const [width, height] = player.size(1280);          // the picture size for 1280 px wide
canvas.width = width;
canvas.height = height;
const now = () => performance.now() / 1000;         // the player counts in seconds

function tick() {
  if (player.frame(now(), width)) player.draw(ctx);
  for (const event of JSON.parse(player.events())) {
    // event.type is "play", "toggle" or "stop" (sound and video), "open" (a link) or "end"
  }
  requestAnimationFrame(tick);
}

canvas.addEventListener('click', e =>
  player.click(e.offsetX / canvas.clientWidth, e.offsetY / canvas.clientHeight, now()));
document.addEventListener('keydown', e => {
  if (e.key === 'ArrowRight') player.next(now());
  if (e.key === 'ArrowLeft') player.prev(now());
});
tick();
```

**The main calls:**

| Call | What it does |
| --- | --- |
| `addFont(bytes)` | Adds a font file (TTF, OTF or TTC). Call it before opening a presentation. |
| `new PptxPlayer(bytes)` | Opens a presentation. |
| `info()` | The slide size, the slides, their click steps and the fonts used (JSON). |
| `size(width)` | The picture's size in pixels for a canvas that wide: `[width, height]`. |
| `frame(now, width)` | Moves the show on to time `now`. Returns true when there is a new picture. |
| `draw(ctx)`, `drawOffscreen(ctx)` | Puts the picture on a canvas, or on an `OffscreenCanvas` in a Web Worker. |
| `next(now)`, `prev(now)`, `goto(index, now)` | Moves forward, back, or to a slide. |
| `click(x, y, now)` | A click on the slide (x and y from 0 to 1). It works like a click in PowerPoint: it follows a link, starts a video or a trigger, or moves on. |
| `pointer(x, y, now)` | Whether a click there would do something, to show a hand cursor. |
| `events()` | What happened since the last call (JSON list). |
| `status()` | Which slide and step the show is at, and whether it has ended (JSON). |
| `mediaState(id, state)` | Tells the player that a sound or video is stopped (0), playing (1) or paused (2). |

Times are in seconds, and results with JSON are strings. The other calls, for WebGL2 drawing
(`setGpu`, `pictureId`, `textureSize`, `texturePtr`, `transition`) and for loading pictures slide
by slide (`slideMedia`, `setMedia`), are described in [`player/src/web.rs`](player/src/web.rs).

## Building

You need Docker and PowerShell 7. Rust and the other build tools run inside a container, so
nothing else is installed.

```powershell
pwsh -File player/build.ps1
```

This writes `web-pptx-player_bg.wasm`, `web-pptx-player.js` and `manifest.json` to
`dist/mixed`. The first build takes several minutes; later ones are faster.

To run the tests (needs Rust):

```sh
cargo test --workspace
```

## What's in the repository

| Folder | What it is |
| --- | --- |
| `player/` | The player: the slide show (`src/player.rs`) and the calls your page uses (`src/web.rs`) |
| `crates/pptx` | Reads (and writes) `.pptx` files |
| `crates/model` | The presentation in memory: slides, shapes, text, themes |
| `crates/render` | Draws slides into pictures |
| `crates/text`, `crates/fonts` | Lays out text; finds and reads fonts |
| `crates/anim` | Timing of animations and transitions |
| `crates/geom`, `crates/color` | Shapes and sizes; colours |
| `vendor/craft-libs/drawingml` | A library from craft-libs with one fix, until the fix is in craft-libs itself |

## Credits and license

The libraries in `crates/` come from [DeckCraft](https://github.com/storytold/deckcraft), an
open-source presentation app. web-pptx-player is a separate project and is not made by the
DeckCraft team. [NOTICE](NOTICE) lists what came from where and what was changed.

License: MIT or Apache-2.0, whichever you prefer.
