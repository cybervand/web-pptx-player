// web-pptx-player for a page: the player runs in a Web Worker (worker.js) and draws on the page's
// canvas, so opening a presentation and drawing slides never block the page.
//
//   import { PlayerWorker } from './player.js';
//   const player = new PlayerWorker();
//   player.onEvents = events => media.handle(events);        // see media.js
//   player.init({ canvas, deck, fonts, width: 1280 });        // canvas: an HTMLCanvasElement
//   await player.step('deck');                                // opened; .info has the slides
//   player.prepare();                                         // draw the first slide
//   await player.step('frame');
//   player.start();                                           // the show's clock starts
//
// Everything is asynchronous: commands are messages to the worker, and questions (status,
// snapshot, slideMedia, mediaData) answer with promises.

export class PlayerWorker {
  /**
   * @param {object} [options]
   * @param {string|URL} [options.workerUrl] where worker.js is (default: next to this file)
   */
  constructor({ workerUrl = new URL('./worker.js', import.meta.url) } = {}) {
    /** Called with the show's status (JSON from the player) whenever it changes. */
    this.onStatus = null;
    /** Called with a list of events: media to play, links to open, the end, … (see README). */
    this.onEvents = null;
    /** Called with whether a click at the last pointer position would do something. */
    this.onPointer = null;
    /** Called with timings for each slide shown: {slide, first, frames, avg, max, toScreen} (ms). */
    this.onPerf = null;
    /** Called with an Error when something goes wrong in the worker. */
    this.onError = null;
    /** The presentation (JSON from the player), once step('deck') is done. */
    this.info = null;

    this._steps = {};
    for (const s of ['loaded', 'player', 'fonts', 'deck', 'frame']) {
      let resolve;
      const promise = new Promise(r => { resolve = r; });
      this._steps[s] = { promise, resolve };
    }
    this._replies = new Map();
    this._media = new Map();          // media item -> Promise of {bytes, contentType}
    this._mediaWaiters = new Map();   // media item -> resolve
    this._nextId = 1;
    this.worker = new Worker(workerUrl, { type: 'module' });
    this.worker.onmessage = ({ data: m }) => this._message(m);
    this.worker.onerror = e => this._error(new Error(`web-pptx-player worker: ${e.message || 'could not start'}`));
  }

  /**
   * Resolves when the worker has done a step: 'loaded' (worker started), 'player' (the player
   * module is running), 'fonts', 'deck' (the presentation is open; the result has `info` and
   * `first`, the pictures the first slide still needs), 'frame' (the first slide is drawn).
   * Each result also has `ms`, how long the step took.
   */
  step(name) { return this._steps[name].promise; }

  /**
   * Open a presentation. The deck and font buffers are moved to the worker, not copied.
   * @param {object} o
   * @param {HTMLCanvasElement} o.canvas the canvas to draw on (handed to the worker)
   * @param {ArrayBuffer} o.deck the .pptx file
   * @param {ArrayBuffer[]} [o.fonts] font files (TTF, OTF, TTC) for the slides' text
   * @param {number} o.width the canvas width in pixels to draw for
   * @param {boolean} [o.gpu] draw with WebGL2 where available (default true)
   * @param {WebAssembly.Module|string|URL} [o.module] the player module, compiled or its address
   *   (default: web-pptx-player_bg.wasm next to worker.js)
   */
  init({ canvas, deck, fonts = [], width, gpu = true, module }) {
    const offscreen = canvas.transferControlToOffscreen();
    this._send('init', { module, fonts, deck, canvas: offscreen, width, gpu }, [offscreen, deck, ...fonts]);
    this._steps.deck.promise.then(d => { this.info = d.info; });
  }

  /** Draw the first slide (after its pictures are there, when loading slide by slide). */
  prepare() { this._send('prepare'); }
  /** Start the show's clock. */
  start() { this._send('start'); }
  /** The canvas width to draw for has changed. */
  resize(width) { this._send('resize', { width }); }
  next() { this._send('next'); }
  prev() { this._send('prev'); }
  /** Go to slide `index` (counting hidden slides; see info.order for the show's order). */
  goto(index) { this._send('goto', { index }); }
  /** A click at (x, y), fractions (0–1) of the slide's width and height. */
  click(x, y) { this._send('click', { x, y }); }
  /** Ask whether a click at (x, y) would do something; the answer comes to onPointer. */
  pointer(x, y) { this._send('pointer', { x, y }); }
  /** Tell the player what a sound or video is doing: 0 stopped, 1 playing, 2 paused. */
  mediaState(id, state) { this._send('media', { id, state }); }
  /** Hand the player a picture it was opened without (moved, not copied). */
  setMedia(media, bytes) { this._send('setMedia', { media, bytes }, [bytes]); }
  /** The pictures slide `slide` needs: [[media, name, contentType, hasBytes], …]. */
  slideMedia(slide) { return this._ask('slideMedia', { slide }).then(m => m.list); }
  /** The show's status now. */
  status() { return this._ask('status').then(m => m.status); }
  /** The canvas as a PNG Blob. */
  snapshot() { return this._ask('snapshot').then(m => m.blob); }
  /** An embedded media item's bytes and content type: {bytes, contentType} (bytes may be null). */
  mediaData(media) {
    if (!this._media.has(media)) {
      this._media.set(media, new Promise(resolve => {
        this._mediaWaiters.set(media, resolve);
        this._send('mediaData', { media });
      }));
    }
    return this._media.get(media);
  }
  /** Stop the worker. */
  terminate() { this.worker.terminate(); }

  _send(type, data = {}, transfer = []) { this.worker.postMessage({ type, ...data }, transfer); }
  _ask(type, data = {}) {
    return new Promise(resolve => {
      const id = this._nextId++;
      this._replies.set(id, resolve);
      this._send(type, { id, ...data });
    });
  }
  _error(err) { if (this.onError) this.onError(err); else console.error(err); }
  _message(m) {
    switch (m.type) {
      case 'loaded': this._steps.loaded.resolve(m); break;
      case 'prepared': this._steps[m.step].resolve(m); break;
      case 'status': if (this.onStatus) this.onStatus(m.status); break;
      case 'events': if (this.onEvents) this.onEvents(m.events); break;
      case 'pointer': if (this.onPointer) this.onPointer(m.clickable); break;
      case 'perf': if (this.onPerf) this.onPerf(m); break;
      case 'mediaData': {
        const r = this._mediaWaiters.get(m.media);
        if (r) { this._mediaWaiters.delete(m.media); r({ bytes: m.bytes, contentType: m.contentType }); }
        break;
      }
      case 'snapshot': case 'statusReply': case 'slideMediaReply': {
        const r = this._replies.get(m.id);
        this._replies.delete(m.id);
        if (r) r(m);
        break;
      }
      case 'error': this._error(new Error(m.message)); break;
    }
  }
}
