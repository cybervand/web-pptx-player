// web-pptx-player in a Web Worker.
//
// The worker owns the player, the canvas (an OffscreenCanvas the page handed over) and the frame
// loop, so opening a presentation and drawing slides never block the page. The page keeps its own
// buttons and keys, and plays sound and video (media elements only exist on the page). Use it
// through player.js (PlayerWorker), which wraps these messages:
//
//   page -> worker   init {module, fonts, deck, canvas, width, gpu}, prepare, start,
//                    resize {width}, next, prev, goto {index}, click {x, y}, pointer {x, y},
//                    media {id, state}, mediaData {media}, setMedia {media, bytes},
//                    slideMedia {id, slide}, snapshot {id}, status {id}
//   worker -> page   loaded, prepared {step, ms, ...}, status {status}, events {events},
//                    pointer {clickable}, perf {...}, mediaData {media, bytes, contentType},
//                    slideMediaReply {id, list}, snapshot {id, blob}, statusReply {id, status},
//                    error {message}
//
// Slide by slide: the presentation can come without its pictures. After opening it, the worker
// says which pictures the first slide needs (prepared deck: first); the page sends them
// (setMedia) and then asks for the first picture (prepare). While the show runs, the page can
// fetch each next slide's pictures ahead (slideMedia, setMedia). A slide whose pictures are not
// there yet waits, with the previous one on screen: the player sends a `need` event, and `ready`
// when it goes on.
//
// Drawing: with WebGL2 (the default), the player's pictures go to the GPU as textures and the GPU
// scales them to the canvas. Moving frames are drawn smaller by the player, and transitions come
// as layers of triangles over the two slides' pictures, so nothing is redrawn while a transition
// plays. Without WebGL2 (or with gpu: false) the player's finished pictures are put on a 2D canvas.
//
// Times: the worker reads its own clock (performance.now() here), so inputs carry no times.
import init, { PptxPlayer, addFont } from './web-pptx-player.js';

let wasm = null, player = null, canvas = null, ctx = null, gl = null;
let started = false, lastStatus = '', redraw = false;
const now = () => performance.now() / 1000;
const post = (type, data = {}, transfer = []) => self.postMessage({ type, ...data }, transfer);
const nextFrame = self.requestAnimationFrame
  ? cb => self.requestAnimationFrame(cb)
  : cb => setTimeout(cb, 16);

// ---- WebGL2: pictures as textures, transitions as textured triangles ----
let prog, loc, vbuf, ibuf;
const textures = new Map();          // picture number -> { tex, w, h }

function startGL() {
  gl = canvas.getContext('webgl2', { alpha: false, antialias: false, premultipliedAlpha: true, preserveDrawingBuffer: true });
  if (!gl) return false;
  const shader = (type, src) => {
    const s = gl.createShader(type);
    gl.shaderSource(s, src);
    gl.compileShader(s);
    if (!gl.getShaderParameter(s, gl.COMPILE_STATUS)) throw new Error(gl.getShaderInfoLog(s));
    return s;
  };
  prog = gl.createProgram();
  gl.attachShader(prog, shader(gl.VERTEX_SHADER, `#version 300 es
    in vec2 pos; in vec2 uv; in float a;
    out vec2 vuv; out float va;
    void main() { vuv = uv; va = a; gl_Position = vec4(pos.x * 2.0 - 1.0, 1.0 - pos.y * 2.0, 0.0, 1.0); }`));
  gl.attachShader(prog, shader(gl.FRAGMENT_SHADER, `#version 300 es
    precision mediump float;
    in vec2 vuv; in float va;
    uniform sampler2D tex; uniform vec4 color; uniform bool useTex;
    out vec4 outColor;
    void main() { outColor = (useTex ? texture(tex, vuv) : color) * va; }`));
  gl.linkProgram(prog);
  if (!gl.getProgramParameter(prog, gl.LINK_STATUS)) throw new Error(gl.getProgramInfoLog(prog));
  gl.useProgram(prog);
  loc = {
    pos: gl.getAttribLocation(prog, 'pos'), uv: gl.getAttribLocation(prog, 'uv'), a: gl.getAttribLocation(prog, 'a'),
    color: gl.getUniformLocation(prog, 'color'), useTex: gl.getUniformLocation(prog, 'useTex'),
  };
  vbuf = gl.createBuffer();
  ibuf = gl.createBuffer();
  gl.bindBuffer(gl.ARRAY_BUFFER, vbuf);
  gl.bindBuffer(gl.ELEMENT_ARRAY_BUFFER, ibuf);
  for (const [name, size, offset] of [['pos', 2, 0], ['uv', 2, 8], ['a', 1, 16]]) {
    gl.enableVertexAttribArray(loc[name]);
    gl.vertexAttribPointer(loc[name], size, gl.FLOAT, false, 20, offset);
  }
  gl.enable(gl.BLEND);
  gl.blendFunc(gl.ONE, gl.ONE_MINUS_SRC_ALPHA);   // the pictures are premultiplied
  gl.pixelStorei(gl.UNPACK_ALIGNMENT, 1);
  return true;
}

// The GPU copy of picture `id`, uploaded straight from the player's memory the first time.
function texture(id) {
  let t = textures.get(id);
  if (t) return t;
  const [w, h, bytes] = player.textureSize(id);
  if (!w) return null;
  const ptr = player.texturePtr(id);
  const tex = gl.createTexture();
  gl.bindTexture(gl.TEXTURE_2D, tex);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
  gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
  gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA8, w, h, 0, gl.RGBA, gl.UNSIGNED_BYTE, new Uint8Array(wasm.memory.buffer, ptr, bytes));
  t = { tex, w, h };
  textures.set(id, t);
  return t;
}

const QUAD = { v: [0, 0, 0, 0, 1, 1, 0, 1, 0, 1, 1, 1, 1, 1, 1, 0, 1, 0, 1, 1], t: [0, 1, 2, 0, 2, 3] };
function drawMesh(mesh, tex, color) {
  gl.bufferData(gl.ARRAY_BUFFER, mesh.v instanceof Float32Array ? mesh.v : new Float32Array(mesh.v), gl.STREAM_DRAW);
  gl.bufferData(gl.ELEMENT_ARRAY_BUFFER, mesh.t instanceof Uint32Array ? mesh.t : new Uint32Array(mesh.t), gl.STREAM_DRAW);
  gl.uniform1i(loc.useTex, tex ? 1 : 0);
  if (tex) gl.bindTexture(gl.TEXTURE_2D, tex.tex);
  else gl.uniform4f(loc.color, color[0] / 255, color[1] / 255, color[2] / 255, 1);
  gl.drawElements(gl.TRIANGLES, mesh.t.length, gl.UNSIGNED_INT, 0);
}

// Consecutive layers that show the same picture (or colour) are drawn in one call: tile and shard
// transitions (Ripple, Vortex, Shred…) have hundreds of small layers. Order is kept, so blending
// is the same as drawing them one by one.
function drawLayers(layers) {
  let run = null;
  const flush = () => {
    if (!run) return;
    drawMesh({ v: new Float32Array(run.v), t: new Uint32Array(run.t) }, run.tex, run.color);
    run = null;
  };
  for (const l of layers) {
    const tex = l.tex ? texture(l.tex) : null;
    if (l.tex && !tex) continue;
    const key = l.tex ? `t${l.tex}` : `c${l.color}`;
    if (!run || run.key !== key) { flush(); run = { key, tex, color: l.color, v: [], t: [] }; }
    const base = run.v.length / 5;
    for (const x of l.v) run.v.push(x);
    for (const i of l.t) run.t.push(base + i);
  }
  flush();
}

function drawGL() {
  gl.viewport(0, 0, canvas.width, canvas.height);
  gl.clearColor(0, 0, 0, 1);
  gl.clear(gl.COLOR_BUFFER_BIT);
  const tr = player.transition();
  if (tr !== 'null') {
    // A transition's pictures stay on the GPU until it ends: a layer can leave a frame and come
    // back in the next (uploading again cost 25 ms a frame).
    drawLayers(JSON.parse(tr).layers);
    return;
  }
  const id = player.pictureId();
  const t = id ? texture(id) : null;
  if (t) drawMesh(QUAD, t, null);
  // Between transitions, pictures not shown any more leave the GPU.
  for (const [k, x] of textures) if (k !== id) { gl.deleteTexture(x.tex); textures.delete(k); }
}

const draw = () => (gl ? drawGL() : player.drawOffscreen(ctx));

// ---- Per-slide timings (perf messages, for a page that wants to measure) ----
let perf = { slide: -1, first: 0, max: 0, frames: 0, sum: 0, draw: 0 };
function trackPerf(ms, drawMs, position) {
  if (position !== perf.slide) {
    sendPerf();
    perf = { slide: position, first: ms + drawMs, max: 0, frames: 0, sum: 0, draw: 0 };
    return;
  }
  perf.max = Math.max(perf.max, ms + drawMs);
  perf.sum += ms + drawMs;
  perf.draw += drawMs;
  perf.frames++;
}
// One slide: its first picture (ms), its moving frames, their average and slowest time (ms) and
// how much of that went to the screen.
function sendPerf() {
  if (perf.slide < 0 || perf.slide === null) return;
  const avg = perf.frames ? perf.sum / perf.frames : 0;
  post('perf', {
    slide: perf.slide, first: perf.first, frames: perf.frames, avg, max: perf.max,
    toScreen: perf.frames ? perf.draw / perf.frames : 0,
  });
}

// The canvas size for a page width: the slide's aspect, at most what the player draws.
function size(width) {
  const [w, h] = player.size(width);
  if (canvas.width !== w || canvas.height !== h) {
    canvas.width = w;   // also clears the canvas
    canvas.height = h;
    return true;
  }
  return false;
}

function loop() {
  const t0 = performance.now();
  const changed = player.frame(now(), canvas.width);
  const t1 = performance.now();
  if (changed || redraw) draw();
  redraw = false;
  const t2 = performance.now();
  const status = player.status();
  if (status !== lastStatus) {
    lastStatus = status;
    post('status', { status: JSON.parse(status) });
  }
  if (changed) trackPerf(t1 - t0, t2 - t1, JSON.parse(status).position);
  const events = JSON.parse(player.events());
  if (events.length) {
    if (events.some(e => e.type === 'end')) sendPerf();
    post('events', { events });
  }
  nextFrame(loop);
}

async function initPlayer(m) {
  let t = performance.now();
  wasm = await init(m.module ? { module_or_path: m.module } : undefined);
  post('prepared', { step: 'player', ms: performance.now() - t });

  t = performance.now();
  let faces = 0;
  for (const buf of m.fonts || []) faces += addFont(new Uint8Array(buf));
  post('prepared', { step: 'fonts', ms: performance.now() - t, faces });

  t = performance.now();
  player = new PptxPlayer(new Uint8Array(m.deck));
  const info = JSON.parse(player.info());
  const first = info.order.length ? JSON.parse(player.slideMedia(info.order[0])) : [];
  post('prepared', { step: 'deck', ms: performance.now() - t, info, first });

  canvas = m.canvas;
  let mode = '2D';
  try {
    if (m.gpu !== false && startGL()) { player.setGpu(true); mode = 'WebGL2'; }
  } catch (e) { gl = null; mode = `2D (WebGL2 failed: ${e.message})`; }
  if (!gl) ctx = canvas.getContext('2d');
  drawMode = mode;
  initWidth = m.width;
}

// The first picture, once the first slide's pictures are there.
let drawMode = '', initWidth = 0;
let lastPrepared = false;
function prepareFirst() {
  lastPrepared = true;
  const t = performance.now();
  size(initWidth);
  player.prepare(canvas.width);
  draw();
  post('prepared', { step: 'frame', ms: performance.now() - t, width: canvas.width, height: canvas.height, mode: drawMode });
}

self.onmessage = async ({ data: m }) => {
  try {
    switch (m.type) {
      case 'init': await initPlayer(m); break;
      case 'prepare': prepareFirst(); break;
      case 'setMedia': player.setMedia(m.media, new Uint8Array(m.bytes)); break;
      case 'slideMedia': post('slideMediaReply', { id: m.id, list: JSON.parse(player.slideMedia(m.slide)) }); break;
      case 'start':
        if (!started) { started = true; nextFrame(loop); }
        break;
      case 'resize':
        if (!player) break;
        initWidth = m.width;
        if (canvas && size(m.width)) {
          if (started) redraw = true;
          else if (drawMode && lastPrepared) { player.prepare(canvas.width); draw(); }
        }
        break;
      case 'next': player.next(now()); break;
      case 'prev': player.prev(now()); break;
      case 'goto': player.goto(m.index, now()); break;
      case 'click': player.click(m.x, m.y, now()); break;
      case 'pointer': post('pointer', { clickable: player.pointer(m.x, m.y, now()) }); break;
      case 'media': player.mediaState(m.id, m.state); break;
      case 'mediaData': {
        const bytes = player.mediaData(m.media);
        post('mediaData', { media: m.media, bytes, contentType: player.mediaType(m.media) || '' }, bytes ? [bytes.buffer] : []);
        break;
      }
      case 'snapshot': post('snapshot', { id: m.id, blob: await canvas.convertToBlob({ type: 'image/png' }) }); break;
      case 'status': post('statusReply', { id: m.id, status: JSON.parse(player.status()) }); break;
    }
  } catch (e) {
    post('error', { message: String((e && e.message) || e) });
  }
};

post('loaded');
