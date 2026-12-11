// Sound and video for web-pptx-player.
//
// The player decides when a presentation's sounds and videos play; this layer plays them with the
// browser's own <audio> and <video> elements, on top of the canvas, and draws their controls:
//
// - A video gets a control bar: play/pause, a position slider with the time, mute, volume and full
//   screen. Clicking the picture plays or pauses, as in PowerPoint. While it plays and the pointer
//   rests, the bar fades out.
// - A sound on the slide gets a round play/pause button over its icon. When it starts, a small
//   bar with the sound's waveform pops up below the icon: it shows how far the sound has come,
//   and the viewer can drag along it to move, with the time under the pointer. It stays while
//   the sound plays or is paused partway, and closes when it ends. The time is counted in
//   seconds for short sounds and in minutes for longer ones.
//
//   import { MediaLayer } from './media.js';
//   const media = new MediaLayer(overlay, {
//     bytes: id => player.mediaData(id),               // the presentation's own media
//     report: (id, state) => player.mediaState(id, state),
//     activate: ev => player.click(ev.rect[0] + ev.rect[2] / 2, ev.rect[1] + ev.rect[3] / 2),
//   });
//   player.onEvents = events => media.handle(events);
//
// `overlay` is an element laid exactly over the canvas (position: absolute; inset: 0), and
// media.css styles it. Nothing is stored: media plays from the page's memory (blob: URLs) or
// from the addresses `source` gives, and the blob: URLs are released when the page closes.

const ICONS = {
  play: '<path d="M8 5v14l11-7z"/>',
  pause: '<path d="M6 5h4v14H6zm8 0h4v14h-4z"/>',
  volume: '<path d="M3 9v6h4l5 5V4L7 9H3zm13.5 3A4.5 4.5 0 0 0 14 8v8a4.5 4.5 0 0 0 2.5-4zM14 3.2v2.1a7 7 0 0 1 0 13.4v2.1a9 9 0 0 0 0-17.6z"/>',
  muted: '<path d="M3 9v6h4l5 5V4L7 9H3zm13.6 3L19 9.6l-1.4-1.4-2.4 2.4-2.4-2.4-1.4 1.4 2.4 2.4-2.4 2.4 1.4 1.4 2.4-2.4 2.4 2.4 1.4-1.4z"/>',
  expand: '<path d="M4 4h6v2H6v4H4zm10 0h6v6h-2V6h-4zM4 14h2v4h4v2H4zm14 0h2v6h-6v-2h4z"/>',
  collapse: '<path d="M8 4h2v6H4V8h4zm6 0h2v4h4v2h-6zM4 14h6v6H8v-4H4zm10 0h6v2h-4v4h-2z"/>',
};
const icon = (name, size = 20) =>
  `<svg viewBox="0 0 24 24" width="${size}" height="${size}" fill="currentColor" aria-hidden="true">${ICONS[name]}</svg>`;
const mmss = secs => {
  const t = Math.max(0, Math.floor(secs || 0));
  return `${Math.floor(t / 60)}:${String(t % 60).padStart(2, '0')}`;
};
const clamp01 = x => Math.min(1, Math.max(0, x));
const pad2 = n => String(n).padStart(2, '0');

/**
 * A time in a sound `len` seconds long, in the unit that suits its length: tenths of a second
 * under 10 s ("1,4"), whole seconds under a minute ("42"), then minutes ("3:20") and hours
 * ("1:30:00"). Seconds-only times need the unit after them (`secondsOnly`).
 */
function clock(secs, len, locale) {
  const t = Math.max(0, secs || 0);
  if (len < 60) {
    const tenths = len < 10;
    const v = tenths ? Math.floor(t * 10) / 10 : Math.floor(t);
    return new Intl.NumberFormat(locale, { minimumFractionDigits: tenths ? 1 : 0, maximumFractionDigits: tenths ? 1 : 0 }).format(v);
  }
  const s = Math.floor(t), h = Math.floor(s / 3600), m = Math.floor(s / 60) % 60;
  return len >= 3600 ? `${h}:${pad2(m)}:${pad2(s % 60)}` : `${Math.floor(s / 60)}:${pad2(s % 60)}`;
}
const secondsOnly = len => len < 60;

/** The texts on the controls (screen-reader labels and the time). Replace any for another language. */
export const LABELS = {
  play: 'Play', pause: 'Pause', mute: 'Mute', unmute: 'Unmute', volume: 'Volume',
  videoPosition: 'Position in the video', soundPosition: 'Position in the sound',
  timeOf: (a, b) => `${a} of ${b}`, fullscreen: 'Full screen', exitFullscreen: 'Exit full screen',
  playVideo: 'Play the video', playSound: 'Play the sound', pauseSound: 'Pause the sound',
  /** A time in seconds only (short sounds): "1.4 s". */
  seconds: t => `${t} s`,
};

const DEFAULTS = {
  /** async ev => an address to play ev from, or null to use `bytes` (e.g. media streamed by URL). */
  source: null,
  /** async media => {bytes, contentType}: the presentation's embedded media (PlayerWorker.mediaData). */
  bytes: null,
  /** ev => a poster picture's address for a video that waits (holdAutoVideo), or null. */
  poster: null,
  /** (id, state) => tell the player: 0 stopped, 1 playing, 2 paused (PlayerWorker.mediaState). */
  report: () => {},
  /**
   * ev => the viewer pressed play or pause on a sound's button. Pass it to the player as a click
   * on the sound's icon, so the show stays in charge (it then sends play, toggle or stop). Without
   * it, the button plays and pauses directly.
   */
  activate: null,
  /** Videos never start by themselves: one that would start with its slide waits for the viewer. */
  holdAutoVideo: false,
  /** Options passed to fetch() when this layer downloads a sound for its waveform. */
  fetchInit: {},
  audio: {
    /** A play/pause button on each sound's icon. */
    controls: true,
    /** The bar that pops up below the icon when the sound starts (position and time); false:
     *  the play/pause button only. */
    bar: true,
    /** A position control in the bar. */
    seek: true,
    /** Show the position bar all the time, not only once the sound has started. */
    alwaysShowBar: false,
    /** The position control is the sound's waveform (else a plain slider). */
    waveform: true,
    /** Show the time only for clips at least this long (seconds); 0: always. */
    timeFrom: 0,
    /** Bars in the waveform. */
    bars: 48,
    /** Larger sounds are streamed with a plain slider instead (no waveform). */
    waveformMaxBytes: 16e6,
  },
  labels: LABELS,
  /** The language for numbers in times (decimal comma or point); default: the page's lang. */
  locale: undefined,
  /** (text, level) => a line for a test log; level is 'info' or 'error'. */
  log: () => {},
};

export class MediaLayer {
  /**
   * @param {HTMLElement} container an element laid over the canvas (position: absolute; inset: 0)
   * @param {object} [options] see DEFAULTS above
   */
  constructor(container, options = {}) {
    this.container = container;
    container.classList.add('wpp-media');
    this.o = { ...DEFAULTS, ...options, audio: { ...DEFAULTS.audio, ...(options.audio || {}) }, labels: { ...LABELS, ...(options.labels || {}) } };
    this.voices = new Map();     // clip id -> { id, el, ev, box (video), ctl (sound control), started, pendingSeek }
    this.wanted = new Map();     // clip id -> still wanted (a stop can arrive while its file is on the way)
    this.controls = new Map();   // clip id -> sound control { box, ev, sync }
    this.urls = new Map();       // media item -> Promise of an address
    this.sounds = new Map();     // media item (+wave) -> Promise of { url, peaks, duration }
    this.blobs = [];             // blob: URLs to release
    this._onPageHide = () => this.destroy();
    window.addEventListener('pagehide', this._onPageHide);
  }

  /** Handle the player's events (the ones about media; the rest are ignored). */
  handle(events) {
    for (const ev of events) {
      switch (ev.type) {
        case 'play': this.play(ev); break;
        case 'toggle': this.toggle(ev); break;
        case 'stop': this.stop(ev.id); break;
        case 'clips': this.clips(ev); break;
        case 'clipShown': this.shown(ev.id, ev.shown); break;
      }
    }
  }

  /**
   * Change how sounds are shown, at any time (see `audio` in DEFAULTS): for example
   * `setAudio({ bar: false })` for the play/pause button alone, with no bar popping up, or
   * `setAudio({ waveform: false })` for a plain slider instead of the waveform. Sound controls
   * already on the slide are redrawn; a sound that is playing goes on playing.
   */
  setAudio(options) {
    this.o.audio = { ...this.o.audio, ...options };
    for (const [id, c] of [...this.controls]) {
      const hidden = c.box.hidden;
      this._dropControl(id, c);
      if (!this.o.audio.controls) continue;
      this._soundControl(c.ev);
      const again = this.controls.get(id);
      if (again) again.box.hidden = hidden;
    }
  }

  /** Whether a key press belongs to the media controls (the page should not change slide then). */
  ownsKey(target) {
    if (target instanceof Element && target.closest('.wpp-vid, .wpp-aud')) return true;
    const fs = document.fullscreenElement;
    return !!(fs && fs.closest && fs.closest('.wpp-vid'));
  }

  /** Stop everything and release memory. */
  destroy() {
    for (const v of this.voices.values()) { v.el.pause(); v.el.removeAttribute('src'); }
    this.voices.clear();
    for (const c of this.controls.values()) c.box.remove();
    this.controls.clear();
    this.container.replaceChildren();
    for (const u of this.blobs) URL.revokeObjectURL(u);
    this.blobs = [];
    window.removeEventListener('pagehide', this._onPageHide);
  }

  // ---- What the player asks for ----

  async play(ev) {
    this.wanted.set(ev.id, true);
    const v = await this._voice(ev);
    if (!v) return;
    v.ev = { ...v.ev, ...ev, rect: ev.rect || v.ev.rect };
    v.el.loop = !!ev.loop;
    v.el.volume = clamp01(ev.volume ?? 1);
    v.el.currentTime = v.pendingSeek ?? (ev.trimStart || 0) / 1000;
    v.pendingSeek = null;
    if (ev.video && ev.auto && this.o.holdAutoVideo) {
      // The video waits on its poster frame with a play button; a click or an animation step
      // that plays it still starts it.
      const poster = this.o.poster && this.o.poster(ev);
      if (poster) v.el.poster = poster;
      this.o.log(`Video ${ev.id} waits for the viewer`, 'info');
      return;
    }
    v.started = true;
    v.el.play().then(
      () => this.o.log(`Playing ${ev.video ? 'video' : 'sound'} ${ev.id} (${ev.contentType}, volume ${v.el.volume})`, 'info'),
      err => this.o.log(`Media ${ev.id}: ${err.message}`, 'error'));
  }

  toggle(ev) {
    const v = this.voices.get(ev.id);
    if (v && v.started && !v.el.paused) v.el.pause();
    else if (v && v.started) v.el.play().catch(err => this.o.log(`Media ${ev.id}: ${err.message}`, 'error'));
    else this.play(ev);
  }

  stop(id) {
    this.wanted.set(id, false);
    const v = this.voices.get(id);
    if (!v) return;
    v.el.pause();
    this.o.report(id, 0);
    if (v.ctl) {
      // A sound with a button stays ready to play again from the start.
      v.started = false;
      v.el.currentTime = (v.ev.trimStart || 0) / 1000;
      v.ctl.sync();
      return;
    }
    (v.box || v.el).remove();
    v.el.removeAttribute('src');
    this.voices.delete(id);
  }

  /** A new slide: put buttons on its sounds (they show once the player says the icon is visible). */
  clips(ev) {
    const sounds = (ev.clips || []).filter(c => !c.video && c.rect && onSlide(c.rect));
    const keep = new Set(sounds.map(c => c.id));
    for (const [id, c] of [...this.controls]) {
      if (keep.has(id)) continue;
      this._dropControl(id, c);
      const v = this.voices.get(id);
      // Not playing (a sound can play on across slides): let it go.
      if (v && !v.started) { v.el.removeAttribute('src'); this.voices.delete(id); }
    }
    if (!this.o.audio.controls) return;
    for (const c of sounds) if (!this.controls.has(c.id)) this._soundControl(c);
  }

  /** Take a sound's control off the slide (the sound itself stays). */
  _dropControl(id, c) {
    c.box.remove();
    if (c.detach) c.detach();
    this.controls.delete(id);
    const v = this.voices.get(id);
    if (v && v.ctl === c) v.ctl = null;
  }

  shown(id, shown) {
    const c = this.controls.get(id);
    if (c) c.box.hidden = !shown;
  }

  // ---- Voices: one media element per clip ----

  async _url(ev) {
    if (!this.urls.has(ev.media)) {
      this.urls.set(ev.media, (async () => {
        const url = this.o.source ? await this.o.source(ev) : null;
        if (url) return url;
        if (this.o.bytes) {
          const m = await this.o.bytes(ev.media);
          if (m && m.bytes) {
            const blob = URL.createObjectURL(new Blob([m.bytes], { type: ev.contentType || m.contentType || '' }));
            this.blobs.push(blob);
            return blob;
          }
        }
        return ev.link || null;
      })());
    }
    return this.urls.get(ev.media);
  }

  async _voice(ev) {
    let v = this.voices.get(ev.id);
    if (v) return v;
    const url = await this._url(ev);
    if (!this.wanted.get(ev.id)) return null;
    v = this.voices.get(ev.id);
    if (v) return v;
    if (!url) { this.o.log(`Media ${ev.media}: no data`, 'error'); return null; }
    return this._makeVoice(ev, url);
  }

  _makeVoice(ev, url) {
    const el = ev.video ? document.createElement('video') : new Audio();
    el.src = url;
    el.preload = 'auto';
    const v = { id: ev.id, el, ev, box: null, ctl: null, started: false, pendingSeek: null };
    this.voices.set(ev.id, v);
    if (ev.video) {
      el.playsInline = true;
      v.box = this._videoBox(v);
      this.container.append(v.box);
    }
    el.addEventListener('playing', () => this.o.report(ev.id, 1));
    el.addEventListener('pause', () => { if (!el.ended && v.started) this.o.report(ev.id, 2); });
    el.addEventListener('ended', () => this._finished(v));
    el.addEventListener('timeupdate', () => {
      const end = v.ev.trimEnd > 0 && el.duration ? el.duration - v.ev.trimEnd / 1000 : Infinity;
      if (v.started && el.currentTime >= end) { el.pause(); this._finished(v); }
    });
    el.addEventListener('error', () =>
      this.o.log(`Media ${ev.media} (${ev.contentType}) can't be played: ${el.error && el.error.message}`, 'error'));
    return v;
  }

  _finished(v) {
    this.o.report(v.id, 0);
    if (v.ctl) {
      v.started = false;
      v.el.currentTime = (v.ev.trimStart || 0) / 1000;
      v.ctl.sync();
      return;
    }
    // Rewind after playing, or hidden while not playing: the slide shows its picture again.
    if (v.ev.video && (v.ev.rewind || v.ev.hideWhenStopped)) {
      (v.box || v.el).remove();
      this.voices.delete(v.id);
    }
  }

  // ---- A sound's button and waveform ----

  _soundControl(ev) {
    const a = this.o.audio, L = this.o.labels;
    const box = document.createElement('div');
    box.className = 'wpp-aud';
    box.hidden = true;
    // The control covers the icon: the button over it, the bar below it (above it near the bottom
    // of the slide, and kept on the slide near its left and right edges).
    const [x, y, w, h] = ev.rect;
    Object.assign(box.style, { left: `${x * 100}%`, top: `${y * 100}%`, width: `${w * 100}%`, height: `${h * 100}%` });
    const cx = x + w / 2;
    if (y + h > 0.8) box.classList.add('wpp-above');
    if (cx < 0.2) box.classList.add('wpp-left');
    else if (cx > 0.8) box.classList.add('wpp-right');
    if (a.alwaysShowBar) box.classList.add('wpp-always');
    box.innerHTML = '<button type="button" class="wpp-aud-pp"></button><div class="wpp-aud-bar"></div>';
    const pp = box.querySelector('.wpp-aud-pp');
    const bar = box.querySelector('.wpp-aud-bar');
    let pos = null, wave = null, played = null;
    if (a.seek) {
      if (a.waveform) {
        pos = document.createElement('div');
        pos.className = 'wpp-wave';
        pos.tabIndex = 0;
        pos.setAttribute('role', 'slider');
        pos.innerHTML = '<svg class="wpp-wave-base" preserveAspectRatio="none" aria-hidden="true"></svg>' +
          '<svg class="wpp-wave-played" preserveAspectRatio="none" aria-hidden="true"></svg>' +
          '<span class="wpp-wave-tip" aria-hidden="true" hidden></span>';
        wave = pos.querySelector('.wpp-wave-base');
        played = pos.querySelector('.wpp-wave-played');
      } else {
        pos = document.createElement('input');
        pos.type = 'range';
        pos.className = 'wpp-aud-seek';
        pos.min = '0';
        pos.max = '0';
        pos.step = '0.01';
      }
      pos.setAttribute('aria-label', L.soundPosition);
      bar.append(pos);
    }
    const time = document.createElement('span');
    time.className = 'wpp-time';
    bar.append(time);
    const locale = this.o.locale || document.documentElement.lang || undefined;
    // "0,8 / 1,4 s" for short sounds, "1:05 / 3:20" for longer ones.
    const span = (a, b, len) => (secondsOnly(len) ? L.seconds(`${clock(a, len, locale)} / ${clock(b, len, locale)}`) : `${clock(a, len, locale)} / ${clock(b, len, locale)}`);
    const at1 = (a, len) => (secondsOnly(len) ? L.seconds(clock(a, len, locale)) : clock(a, len, locale));
    this.container.append(box);

    const ctl = { box, ev, sync: () => {} };
    this.controls.set(ev.id, ctl);
    const voice = () => this.voices.get(ev.id);
    const from = () => (ev.trimStart || 0) / 1000;
    const to = () => {
      const v = voice();
      const d = (v && v.el.duration) || ctl.duration || 0;
      return Math.max(from(), d - (ev.trimEnd || 0) / 1000);
    };

    ctl.sync = () => {
      const v = voice();
      const playing = !!(v && v.started && !v.el.paused && !v.el.ended);
      pp.innerHTML = icon(playing ? 'pause' : 'play', 22);
      pp.setAttribute('aria-label', playing ? L.pauseSound : L.playSound);
      box.classList.toggle('wpp-playing', playing);
      // Playing or paused partway: the bar stays up.
      box.classList.toggle('wpp-active', !!(v && v.started));
      const s = from(), e = to(), len = e - s;
      const t = v && v.started ? Math.min(Math.max(v.el.currentTime, s), e) : (v && v.pendingSeek) ?? s;
      const f = len > 0 ? (t - s) / len : 0;
      // Nothing to show below the icon: the bar is off, or has no position control and no time.
      bar.hidden = !a.bar || (!pos && (!len || len < a.timeFrom));
      time.textContent = len ? span(t - s, len, len) : '';
      time.hidden = !len || len < a.timeFrom;
      if (pos) {
        pos.setAttribute('aria-valuetext', L.timeOf(at1(t - s, len), at1(len, len)));
        pos.setAttribute('aria-valuemin', '0');
        pos.setAttribute('aria-valuemax', String(Math.round(len)));
        pos.setAttribute('aria-valuenow', String(Math.round(t - s)));
        if (played) played.style.clipPath = `inset(0 ${((1 - f) * 100).toFixed(2)}% 0 0)`;
        if (pos.type === 'range') {
          pos.min = String(s);
          pos.max = String(e);
          if (!ctl.dragging) pos.value = String(t);
          pos.style.setProperty('--p', `${(f * 100).toFixed(1)}%`);
        }
      }
    };

    // Seek to fraction f of the clip: now if it has started, else when it starts.
    const seekTo = f => {
      const s = from(), e = to();
      if (e <= s) return;
      const t = s + clamp01(f) * (e - s);
      const v = voice();
      if (v && v.started) { v.el.currentTime = t; ctl.sync(); return; }
      if (v) v.pendingSeek = t;
      ctl.sync();
      press();
    };
    const press = () => {
      if (this.o.activate) this.o.activate(ev);
      else this.toggle(ev);
    };
    pp.addEventListener('click', press);
    if (pos && pos.type === 'range') {
      pos.addEventListener('input', () => { ctl.dragging = true; seekTo((Number(pos.value) - from()) / Math.max(0.001, to() - from())); });
      pos.addEventListener('change', () => { ctl.dragging = false; ctl.sync(); });
    } else if (pos) {
      const at = e => { const r = pos.getBoundingClientRect(); return clamp01((e.clientX - r.left) / r.width); };
      // The time at fraction f, in a label above that spot (while pointing, dragging or keying).
      const tip = pos.querySelector('.wpp-wave-tip');
      let tipTimer = 0;
      const showTip = (f, ms) => {
        const s = from(), len = to() - s;
        if (!len) return;
        tip.textContent = at1(f * len, len);
        tip.style.left = `${(f * 100).toFixed(2)}%`;
        tip.hidden = false;
        clearTimeout(tipTimer);
        if (ms) tipTimer = setTimeout(() => { tip.hidden = true; }, ms);
      };
      pos.addEventListener('pointerdown', e => {
        try { pos.setPointerCapture(e.pointerId); } catch { /* a pointer the browser doesn't track */ }
        ctl.dragging = true;
        showTip(at(e));
        seekTo(at(e));
      });
      pos.addEventListener('pointermove', e => {
        showTip(at(e));
        if (ctl.dragging) seekTo(at(e));
      });
      pos.addEventListener('pointerup', e => { ctl.dragging = false; showTip(at(e), 800); });
      pos.addEventListener('pointerleave', () => { if (!ctl.dragging) tip.hidden = true; });
      pos.addEventListener('keydown', e => {
        const s = from(), e2 = to(), len = e2 - s;
        if (!len) return;
        const v = voice();
        const cur = v && v.started ? (v.el.currentTime - s) / len : 0;
        const stepF = Math.max(1, len / 20) / len;
        const f = { ArrowRight: cur + stepF, ArrowUp: cur + stepF, ArrowLeft: cur - stepF, ArrowDown: cur - stepF, Home: 0, End: 0.999 }[e.key];
        if (f === undefined) return;
        e.preventDefault();
        showTip(clamp01(f), 1200);
        seekTo(f);
      });
    }

    // The sound itself: downloaded once (for the waveform) and played from memory, or streamed.
    this._soundData(ev).then(({ url, peaks, duration }) => {
      if (this.controls.get(ev.id) !== ctl) return;    // the slide has changed meanwhile
      ctl.duration = duration || 0;
      if (wave) {
        // No waveform (the sound couldn't be decoded, or is too large): flat bars to seek along.
        const bars = peaks || new Array(this.o.audio.bars).fill(0);
        const path = barsPath(bars);
        for (const svg of [wave, played]) {
          svg.setAttribute('viewBox', `0 0 ${bars.length * 3} 100`);
          svg.innerHTML = `<path d="${path}"/>`;
        }
      }
      let v = this.voices.get(ev.id);
      if (!v && url) v = this._makeVoice(ev, url);
      if (!v) return;
      v.ctl = ctl;
      const events = ['timeupdate', 'play', 'pause', 'ended', 'loadedmetadata', 'durationchange'];
      for (const name of events) v.el.addEventListener(name, ctl.sync);
      ctl.detach = () => { for (const name of events) v.el.removeEventListener(name, ctl.sync); };
      ctl.sync();
    });
    ctl.sync();
  }

  /** A sound's address and waveform: { url, peaks (0–1 per bar, or null), duration }. */
  _soundData(ev) {
    const a = this.o.audio;
    const key = `${ev.media}${a.seek && a.waveform ? '+wave' : ''}`;
    if (!this.sounds.has(key)) {
      this.sounds.set(key, (async () => {
        const url = await this._url(ev);
        if (!url || !a.seek || !a.waveform) return { url, peaks: null, duration: 0 };
        try {
          const res = await fetch(url, url.startsWith('blob:') ? {} : this.o.fetchInit);
          const length = Number(res.headers.get('Content-Length')) || 0;
          if (!res.ok || length > a.waveformMaxBytes) {
            if (res.body) res.body.cancel();
            return { url, peaks: null, duration: 0 };
          }
          const buf = await res.arrayBuffer();
          let playUrl = url;
          if (!url.startsWith('blob:')) {
            // Play from the bytes already here instead of downloading them again.
            playUrl = URL.createObjectURL(new Blob([buf], { type: ev.contentType || res.headers.get('Content-Type') || '' }));
            this.blobs.push(playUrl);
          }
          const w = await waveform(buf, a.bars, (ev.trimStart || 0) / 1000, (ev.trimEnd || 0) / 1000);
          return { url: playUrl, peaks: w ? w.peaks : null, duration: w ? w.duration : 0 };
        } catch (err) {
          this.o.log(`Waveform for ${ev.name || ev.media}: ${err.message}`, 'error');
          return { url, peaks: null, duration: 0 };
        }
      })());
    }
    return this.sounds.get(key);
  }

  // ---- A video's box and control bar ----

  _videoBox(v) {
    const { el } = v, L = this.o.labels;
    const ev = () => v.ev;
    const box = document.createElement('div');
    box.className = 'wpp-vid';
    const [x, y, w, h] = ev().fullScreen || !ev().rect ? [0, 0, 1, 1] : ev().rect;
    Object.assign(box.style, { left: `${x * 100}%`, top: `${y * 100}%`, width: `${w * 100}%`, height: `${h * 100}%` });
    box.innerHTML = '<div class="wpp-vctl"><button type="button" class="wpp-pp"></button><span class="wpp-time"></span>' +
      '<input class="wpp-seek" type="range" min="0" max="0" step="0.01" value="0">' +
      '<button type="button" class="wpp-mute"></button><input class="wpp-vol" type="range" min="0" max="1" step="0.05">' +
      '<button type="button" class="wpp-fs"></button></div><button type="button" class="wpp-bigplay"></button>';
    box.prepend(el);
    const q = sel => box.querySelector(sel);
    const pp = q('.wpp-pp'), time = q('.wpp-time'), seek = q('.wpp-seek'), mute = q('.wpp-mute'), vol = q('.wpp-vol'), fs = q('.wpp-fs'), big = q('.wpp-bigplay');
    big.innerHTML = icon('play', 32);
    big.setAttribute('aria-label', L.playVideo);
    seek.setAttribute('aria-label', L.videoPosition);
    vol.setAttribute('aria-label', L.volume);
    // The clip as trimmed in PowerPoint: from trimStart to the end minus trimEnd.
    const from = () => (ev().trimStart || 0) / 1000;
    const to = () => Math.max(from(), (el.duration || 0) - (ev().trimEnd || 0) / 1000);
    const fill = (input, f) => input.style.setProperty('--p', `${(clamp01(f) * 100).toFixed(1)}%`);
    let dragging = false;
    function sync() {
      const a = from(), b = to(), t = Math.min(Math.max(el.currentTime, a), b);
      seek.min = String(a);
      seek.max = String(b);
      if (!dragging) seek.value = String(t);
      fill(seek, b > a ? (t - a) / (b - a) : 0);
      time.textContent = `${mmss(t - a)} / ${mmss(b - a)}`;
      seek.setAttribute('aria-valuetext', L.timeOf(mmss(t - a), mmss(b - a)));
      const playing = !el.paused && !el.ended;
      pp.innerHTML = icon(playing ? 'pause' : 'play');
      pp.setAttribute('aria-label', playing ? L.pause : L.play);
      const silent = el.muted || el.volume === 0;
      mute.innerHTML = icon(silent ? 'muted' : 'volume');
      mute.setAttribute('aria-label', silent ? L.unmute : L.mute);
      vol.value = String(el.muted ? 0 : el.volume);
      fill(vol, el.muted ? 0 : el.volume);
      vol.setAttribute('aria-valuetext', `${Math.round((el.muted ? 0 : el.volume) * 100)} %`);
      box.classList.toggle('wpp-paused', !playing);
      if (!playing) box.classList.remove('wpp-idle');
      const full = document.fullscreenElement === box;
      fs.innerHTML = icon(full ? 'collapse' : 'expand');
      fs.setAttribute('aria-label', full ? L.exitFullscreen : L.fullscreen);
    }
    for (const name of ['timeupdate', 'play', 'pause', 'ended', 'loadedmetadata', 'durationchange', 'volumechange']) el.addEventListener(name, sync);
    const toggle = () => {
      if (el.paused || el.ended) {
        if (el.ended || el.currentTime >= to() - 0.05) el.currentTime = from();
        v.started = true;
        el.play().catch(err => this.o.log(`Video: ${err.message}`, 'error'));
      } else el.pause();
    };
    pp.addEventListener('click', toggle);
    big.addEventListener('click', toggle);
    el.addEventListener('click', toggle);
    // Full screen: the whole box, so the controls come along (Esc leaves). iPhones only let the
    // video element itself go full screen, with the system's controls.
    fs.addEventListener('click', () => {
      if (document.fullscreenElement === box) document.exitFullscreen();
      else if (box.requestFullscreen) box.requestFullscreen().catch(err => this.o.log(`Full screen: ${err.message}`, 'error'));
      else if (el.webkitEnterFullscreen) el.webkitEnterFullscreen();
    });
    document.addEventListener('fullscreenchange', sync);
    seek.addEventListener('input', () => { dragging = true; el.currentTime = Number(seek.value); sync(); });
    seek.addEventListener('change', () => { dragging = false; sync(); });
    mute.addEventListener('click', () => {
      if (el.muted || el.volume === 0) { el.muted = false; if (el.volume === 0) el.volume = 0.5; } else el.muted = true;
    });
    vol.addEventListener('input', () => { el.volume = Number(vol.value); el.muted = el.volume === 0; });
    // Fade the controls out 2.5 s after the pointer last moved, while the video plays.
    let idle = 0;
    const wake = () => {
      box.classList.remove('wpp-idle');
      clearTimeout(idle);
      idle = setTimeout(() => { if (!el.paused && !el.ended) box.classList.add('wpp-idle'); }, 2500);
    };
    box.addEventListener('pointermove', wake);
    el.addEventListener('play', wake);
    sync();
    return box;
  }
}

/** Whether a shape's box (fractions of the slide) has its centre on the slide. */
function onSlide([x, y, w, h]) {
  const cx = x + w / 2, cy = y + h / 2;
  return cx >= 0 && cx <= 1 && cy >= 0 && cy <= 1;
}

/** Bars for a waveform, as one SVG path in a viewBox `bars * 3` wide and 100 high. */
function barsPath(peaks) {
  return peaks.map((p, i) => {
    const h = Math.max(6, Math.round(p * 100));
    return `M${i * 3} ${(100 - h) / 2}h2v${h}h-2z`;
  }).join('');
}

/**
 * A sound's loudness in `bars` steps (0–1 each, loudest = 1), between `trimStart` seconds and
 * `trimEnd` seconds before the end, decoded with the browser's own decoder. Null where the browser
 * can't decode it.
 */
async function waveform(buf, bars, trimStart, trimEnd) {
  const Ctx = self.OfflineAudioContext || self.webkitOfflineAudioContext;
  if (!Ctx) return null;
  const audio = await new Ctx(1, 1, 44100).decodeAudioData(buf.slice(0));
  const rate = audio.sampleRate;
  const start = Math.min(audio.length, Math.floor(trimStart * rate));
  const end = Math.max(start + 1, audio.length - Math.floor(trimEnd * rate));
  const channels = [...Array(audio.numberOfChannels)].map((_, c) => audio.getChannelData(c));
  const peaks = new Array(bars).fill(0);
  for (let b = 0; b < bars; b++) {
    const from = start + Math.floor((b * (end - start)) / bars);
    const to = Math.max(from + 1, start + Math.floor(((b + 1) * (end - start)) / bars));
    const step = Math.max(1, Math.floor((to - from) / 4000));
    let peak = 0;
    for (const d of channels) for (let i = from; i < to; i += step) { const v = Math.abs(d[i]); if (v > peak) peak = v; }
    peaks[b] = peak;
  }
  const max = Math.max(...peaks) || 1;
  return { peaks: peaks.map(p => p / max), duration: audio.duration };
}
