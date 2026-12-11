# web-pptx-player

**Play PowerPoint presentations in a web browser.**

web-pptx-player is a powerpoint pptx player: it can handle slides, animations, transitions, sound and video.
It is written in Rust and runs in the browser as WebAssembly. No plugin is needed, and nothing is
converted on a server.

> **Status: early.** It plays its full sample presentation correctly, but the API will still
> change.

## What it can do

- **Slides:** shapes, text, tables, charts, gradients, shadows and other effects, and pictures
  (PNG, JPEG, GIF, WebP, TIFF, BMP, EMF, WMF and SVG).
- **Slide show:** clicks, animations, triggers, transitions (Morph included), automatic timings,
  hyperlinks and hidden slides.
- **Sound and video, with their own controls:** played by the browser's own `<audio>` and
  `<video>` elements, so every format the browser knows works.
  - Videos get a control bar: play/pause, position and time, volume and full screen.
  - Sounds get a play/pause button over their icon. When one starts, its waveform pops up below
    it, to scrub along, with the time.
  - Videos can be set to wait for the viewer instead of starting by themselves.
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
4. When something has to happen outside the canvas, the player reports an event:
   - a sound or video to play or stop, which `media.js` plays and puts controls on;
   - a web link to open, and the end of the presentation, which your page handles.

## Try it

The build puts everything in `dist/mixed`. Serve that folder over HTTP (browsers don't run these
from `file://`), for example with `python -m http.server`, and open:

- `sample.html`: the [sample presentation](sample/), made of open photos, music and video, with
  everything the player can do;
- `example.html`: a plain page that plays a `.pptx` you choose.

## Using it in a page

A page needs a canvas with an empty element over it for the sound and video controls:

```html
<link rel="stylesheet" href="media.css">
<div style="position: relative">
  <canvas id="canvas"></canvas>
  <div id="media"></div>
</div>
```

```js
import { PlayerWorker } from './player.js';
import { MediaLayer } from './media.js';

const canvas = document.getElementById('canvas');
const player = new PlayerWorker();                   // the player, in a Web Worker
const media = new MediaLayer(document.getElementById('media'), {
  bytes: id => player.mediaData(id),                 // the presentation's own sounds and videos
  report: (id, state) => player.mediaState(id, state),
  activate: ev => player.click(ev.rect[0] + ev.rect[2] / 2, ev.rect[1] + ev.rect[3] / 2),
});
player.onEvents = events => {
  media.handle(events);                              // sound and video
  for (const ev of events) if (ev.type === 'open') window.open(ev.url, '_blank', 'noopener');
};

// pptxBytes, fontBytes: ArrayBuffers, e.g. from fetch(…).then(r => r.arrayBuffer())
player.init({ canvas, deck: pptxBytes, fonts: [fontBytes], width: 1280 });
await player.step('deck');                           // opened: player.info has the slides
player.prepare();                                    // draw the first slide
await player.step('frame');
player.start();

canvas.addEventListener('click', e => {
  const r = canvas.getBoundingClientRect();
  player.click((e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height);
});
document.addEventListener('keydown', e => {
  if (media.ownsKey(e.target)) return;               // the arrow keys belong to a slider
  if (e.key === 'ArrowRight') player.next();
  if (e.key === 'ArrowLeft') player.prev();
});
```

**The parts:**

| File | What it does |
| --- | --- |
| `player.js` | `PlayerWorker`: runs the player in a Web Worker, drawing with WebGL2 where it can. Commands (`next`, `prev`, `goto`, `click`, `resize`, …) and answers (`onEvents`, `onStatus`, `status()`, `snapshot()`, …). |
| `media.js` | `MediaLayer`: plays the sounds and videos and draws their controls. Options: videos that wait for the viewer (`holdAutoVideo`), the sound bar (`audio: { bar, seek, waveform, timeFrom, alwaysShowBar }`, also changeable at any time with `setAudio`, e.g. `setAudio({ bar: false })` to turn the waveform bar off), the texts (`labels`, for another language), and where media comes from (`source`, `bytes`). |
| `media.css` | The controls' look. Change it with CSS variables such as `--wpp-accent`, `--wpp-control-bg` and `--wpp-focus`. |
| `worker.js` | The worker itself; `PlayerWorker` starts it. |

### Using the player directly

Without the worker and the media layer, a page can drive the player itself:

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
    // "play", "toggle", "stop", "clips", "clipShown" (sound and video), "open" (a link), "end"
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

This writes to `dist/mixed`:

- `web-pptx-player_bg.wasm` and `web-pptx-player.js`: the player;
- `player.js`, `worker.js`, `media.js` and `media.css`: the page side;
- `example.html` and `sample.html`, with `sample/`: the example page, and the sample presentation
  with its fonts and the page that plays it;
- `manifest.json`: the player's file sizes, for a page that shows download progress.

The first build takes several minutes; later ones are faster.

To run the tests (needs Rust):

```sh
cargo test --workspace
```

## What's in the repository

| Folder | What it is |
| --- | --- |
| `player/` | The player: the slide show (`src/player.rs`) and the calls your page uses (`src/web.rs`) |
| `web/` | The page side: the player in a Web Worker, sound and video with their controls, the example and sample pages |
| `sample/` | The sample presentation, every file inside it, PowerPoint's pictures of its slides, and the scripts that make it |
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
