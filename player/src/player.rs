//! The player: DeckCraft's slide show without the editor.
//!
//! It reads a .pptx, steps through it as the show does (click steps, triggered animations,
//! transitions including Morph, automatic timings, links) and draws each frame into an RGBA
//! picture on the CPU (`web-pptx-player-render`). Nothing here depends on egui, a GPU or a window.
//!
//! Sound and video are not decoded here. The player says what to play, where and how
//! ([`Player::take_events`]); the page plays it with the browser's own media elements and tells
//! the player back what is playing ([`Player::media_state`]), which decides whether a clip set to
//! hide while not playing is drawn.
//!
//! The show logic follows DeckCraft's `crates/ui-egui/src/show` (`Show::apply`, `after_enter`,
//! `cue_media`, `queue_clock_actions`, `shapes_under_pointer`, `show_media`, `run_media_cues`)
//! minus what a web page has no use for: presenter view, pen and laser, zoom, See All Slides,
//! rehearsal, blank screens.
#![forbid(unsafe_code)]

use std::collections::{BTreeSet, HashMap, HashSet};
use std::sync::Arc;

use web_pptx_player_anim::{AnimState, Click, HitShape, Layer, LinkJump, ShowAction, ShowState, Source, StepStamp, Timeline, TriggerPlay};
use web_pptx_player_fonts::FontDb;
use web_pptx_player_model::resolve::{self, Ctx};
use web_pptx_player_model::text::{Bullet, Hyperlink, TextBody};
use web_pptx_player_model::{MediaClip, Presentation, Shape, ShapeId, ShapeKind, Xfrm};
use web_pptx_player_render::{Image, ParaState, PathMorph, PlacedLink, PlacedShape, RenderOpts, ShapeState, SlidePart, SlideParts, TextMorph};
use serde_json::{Value, json};

/// The voice id of a slide transition's sound (no shape has it).
pub const TRANSITION_SOUND: u32 = u32::MAX;
/// The widest picture the player draws. A wider canvas shows it stretched.
pub const MAX_WIDTH: u32 = 3840;
/// In GPU mode, the widest picture drawn while something moves (scaled up by the GPU).
pub const MOTION_WIDTH: u32 = 1280;

/// What the page reports about a voice it plays.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Voice {
    /// Stopped or played to its end.
    Stopped,
    Playing,
    Paused,
}

impl Voice {
    pub fn from_code(code: u8) -> Voice {
        match code {
            1 => Voice::Playing,
            2 => Voice::Paused,
            _ => Voice::Stopped,
        }
    }
}

/// What the current slide picture was drawn for: the same key draws the same picture.
#[derive(Clone, Debug, PartialEq)]
struct Key {
    slide: usize,
    step: usize,
    playing: bool,
    size: (u32, u32),
    hidden: Vec<ShapeId>,
    plays: Vec<(ShapeId, usize)>,
}

/// A slide transition being played.
struct Trans {
    /// The slide left behind (Morph matches its shapes).
    from: Option<usize>,
    kind: String,
    option: String,
    start: f64,
    dur: f64,
    /// Going back plays the transition of the slide left behind, from its end to its start.
    reverse: bool,
    /// The last picture of the slide left behind, and its number.
    old: Option<Image>,
    old_id: u32,
    /// Backgrounds and contents of both slides, for transitions that move contents over
    /// backgrounds; rendered once. Numbers: old back, old content, new back, new content.
    parts: Option<SlideParts>,
    parts_ids: [u32; 4],
}

pub struct Player {
    doc: Presentation,
    state: ShowState,
    tl: Option<(usize, Timeline)>,
    started: bool,
    step_start: f64,
    slide_start: f64,
    step_end: f64,
    trans: Option<Trans>,
    /// The main step whose media effects are being set off, and how far into it they have been.
    media_clock: Option<(usize, f64)>,
    /// Media effects set off and not yet carried out: (shape, effect id, set off by the slide
    /// appearing rather than by a click).
    media_cues: Vec<(ShapeId, String, bool)>,
    /// The step whose media effects are being set off started by itself as the slide appeared
    /// (PowerPoint's "start automatically" is such a step), not by a click.
    media_auto: bool,
    /// The slide whose media was last started (`Some(None)`: the end).
    media_slide: Option<Option<usize>>,
    last_viewed: Option<usize>,
    /// Voices the page was asked to play, with the clip each was started with.
    voices: HashMap<u32, MediaClip>,
    /// What the page reports about each voice.
    voice_state: HashMap<u32, Voice>,
    /// Whether each media shape on the current slide is showing, as last told to the page
    /// (`clipShown` events).
    clip_shown: HashMap<u32, bool>,
    events: Vec<Value>,
    end_sent: bool,
    /// The current slide's latest picture.
    slide_frame: Option<(usize, Image)>,
    /// The transition frame, while a transition plays (drawn on the CPU).
    trans_frame: Option<Image>,
    /// Every picture gets a new number, so a page that keeps pictures on the GPU knows when to
    /// upload one ([`Player::texture`]).
    slide_frame_id: u32,
    trans_frame_id: u32,
    next_id: u32,
    /// GPU mode (the page draws with WebGL): moving frames are drawn smaller and scaled up by the
    /// GPU, and transitions are not composited here but handed over as layers
    /// ([`Player::transition`]).
    gpu: bool,
    /// The progress of the transition the page should draw this frame (GPU mode).
    gpu_p: Option<f64>,
    gpu_shown: bool,
    key: Option<Key>,
    /// The current slide's background, master and layout graphics, under its animation frames.
    backdrop: Option<(usize, (u32, u32), Image)>,
    /// Click areas of slide `.0`: hyperlinks and shape actions, and its shapes in drawing order.
    links: Option<(usize, Vec<PlacedLink>, Vec<PlacedShape>)>,
    /// The pictures each slide needs (slide index -> media item numbers), worked out once.
    needs: HashMap<usize, Vec<u32>>,
    /// Since when the current slide waits for its pictures (its clocks don't run meanwhile).
    hold: Option<f64>,
    /// The slide a `need` event was sent for.
    need_sent: Option<usize>,
}

impl Player {
    /// Open a .pptx (or .ppsx/.potx) and set the show at its first slide.
    pub fn open(bytes: &[u8]) -> Result<Player, String> {
        let doc = web_pptx_player_pptx::import(bytes).map_err(|e| e.to_string())?;
        install_embedded_fonts(&doc);
        let state = ShowState::new(&doc);
        Ok(Player {
            doc,
            state,
            tl: None,
            started: false,
            step_start: 0.0,
            slide_start: 0.0,
            step_end: 0.0,
            trans: None,
            media_clock: None,
            media_cues: vec![],
            media_auto: false,
            media_slide: None,
            last_viewed: None,
            voices: HashMap::new(),
            voice_state: HashMap::new(),
            clip_shown: HashMap::new(),
            events: vec![],
            end_sent: false,
            slide_frame: None,
            trans_frame: None,
            slide_frame_id: 0,
            trans_frame_id: 0,
            next_id: 0,
            gpu: false,
            gpu_p: None,
            gpu_shown: false,
            key: None,
            backdrop: None,
            links: None,
            needs: HashMap::new(),
            hold: None,
            need_sent: None,
        })
    }

    fn new_id(&mut self) -> u32 {
        self.next_id = self.next_id.wrapping_add(1).max(1);
        self.next_id
    }

    /// GPU mode on or off (see the `gpu` field).
    pub fn set_gpu(&mut self, on: bool) {
        self.gpu = on;
    }

    /// The number of the picture [`Player::picture`] returns (0: none).
    pub fn picture_id(&self) -> u32 {
        if self.trans_frame.is_some() {
            self.trans_frame_id
        } else if self.slide_frame.is_some() {
            self.slide_frame_id
        } else {
            // Waiting for a slide's pictures: the slide left behind stays on screen.
            self.trans.as_ref().filter(|t| t.old.is_some()).map_or(0, |t| t.old_id)
        }
    }

    /// Picture number `id`, if the player still holds it: the slide, a CPU transition frame, or
    /// one of the current transition's slide pictures. Premultiplied RGBA.
    pub fn texture(&self, id: u32) -> Option<&Image> {
        if id == 0 {
            return None;
        }
        if id == self.slide_frame_id {
            return self.slide_frame.as_ref().map(|(_, img)| img);
        }
        if id == self.trans_frame_id {
            return self.trans_frame.as_ref();
        }
        let tr = self.trans.as_ref()?;
        if id == tr.old_id {
            return tr.old.as_ref();
        }
        let p = tr.parts.as_ref()?;
        match tr.parts_ids.iter().position(|&x| x == id)? {
            0 => p.old_back.as_ref(),
            1 => p.old_content.as_ref(),
            2 => Some(&p.new_back),
            _ => Some(&p.new_content),
        }
    }

    /// The transition to draw this frame (GPU mode), or null: its layers as triangles, each with
    /// the picture it shows (`tex`, a number for [`Player::texture`]) or a colour, and per vertex
    /// x, y (0..1 over the slide), u, v (0..1 over the picture) and opacity.
    pub fn transition(&self) -> Value {
        let (Some(tr), Some(p)) = (self.trans.as_ref(), self.gpu_p) else { return Value::Null };
        let (sw, sh) = slide_wh(&self.doc);
        let new = self.slide_frame.as_ref().map(|_| self.slide_frame_id);
        let old = tr.old.as_ref().map(|_| tr.old_id);
        let part = |k: usize| -> Option<u32> {
            let p = tr.parts.as_ref()?;
            let present = match k {
                0 => p.old_back.is_some(),
                1 => p.old_content.is_some(),
                _ => true,
            };
            present.then_some(tr.parts_ids[k])
        };
        let mut layers = vec![];
        for l in transition_layers(&tr.kind, &tr.option, tr.reverse, p, sw / sh) {
            // Without the slides in parts, a background stands for the whole slide and content
            // draws nothing (as `composite_transition` does).
            let source = match (l.source.is_part(), tr.parts.is_some()) {
                (true, false) => match l.source.whole() {
                    Some(s) => s,
                    None => continue,
                },
                _ => l.source,
            };
            // A picture, or a colour: black stands in for an old slide that was never shown.
            let (tex, color) = match source {
                Source::Old => (old, if old.is_none() { Some([0, 0, 0]) } else { None }),
                Source::New => (new, None),
                Source::Black => (None, Some([0, 0, 0])),
                Source::White => (None, Some([255, 255, 255])),
                Source::OldBack => (part(0), if part(0).is_none() { Some([0, 0, 0]) } else { None }),
                Source::NewBack => (part(2), None),
                Source::OldContent => match part(1) {
                    Some(t) => (Some(t), None),
                    None => continue,
                },
                Source::NewContent => (part(3), None),
            };
            if tex.is_none() && color.is_none() {
                continue;
            }
            let (verts, tris) = web_pptx_player_anim::layer_mesh(&l);
            let v: Vec<f64> = verts.iter().flat_map(|m| [m.pos[0], m.pos[1], m.uv[0], m.uv[1], m.a.clamp(0.0, 1.0)]).collect();
            let t: Vec<u32> = tris.iter().flatten().copied().collect();
            layers.push(json!({"tex": tex, "color": color, "v": v, "t": t}));
        }
        json!({"layers": layers})
    }

    /// Add a font file (TTF, OTF or a collection) for slide text. Returns the faces added.
    pub fn add_font(bytes: Vec<u8>) -> usize {
        FontDb::global().add_font(bytes)
    }

    /// The deck: slide size in points, the slides the show visits with their click steps, and
    /// the font families its text uses (`missingFonts`: not loaded under that name, so drawn in
    /// a substitute).
    pub fn info(&self) -> Value {
        let (w, h) = slide_wh(&self.doc);
        let order = web_pptx_player_anim::show_order(&self.doc);
        let steps: Vec<usize> = order.iter().map(|&i| ShowState::steps(&self.doc, i)).collect();
        let db = FontDb::global();
        let fonts = used_fonts(&self.doc);
        let missing: Vec<&String> = fonts.iter().filter(|f| !db.has_family(f)).collect();
        json!({
            "width": w, "height": h, "title": self.doc.props.title, "slides": self.doc.slides.len(),
            "order": order, "steps": steps, "fonts": fonts, "missingFonts": missing,
        })
    }

    /// Where the show is.
    pub fn status(&self) -> Value {
        let order = web_pptx_player_anim::show_order(&self.doc);
        let i = self.state.slide;
        json!({
            "slide": i, "position": order.iter().position(|&s| s == i), "total": order.len(),
            "step": self.state.step, "steps": ShowState::steps(&self.doc, i), "playing": self.state.playing,
            "ended": self.state.ended, "transition": self.trans.is_some(),
            "next": self.state.peek_next(&self.doc), "waiting": self.hold.is_some(),
        })
    }

    /// The picture size for a canvas `width` pixels wide (the slide's aspect).
    pub fn size_for(&self, width: u32) -> (u32, u32) {
        let (sw, sh) = slide_wh(&self.doc);
        let w = width.clamp(16, MAX_WIDTH);
        let h = (f64::from(w) * sh / sw).round().clamp(1.0, f64::from(MAX_WIDTH) * 4.0) as u32;
        (w, h)
    }

    /// The picture to show: the transition frame while one plays, else the slide.
    pub fn picture(&self) -> Option<&Image> {
        self.trans_frame
            .as_ref()
            .or(self.slide_frame.as_ref().map(|(_, img)| img))
            .or(self.trans.as_ref().and_then(|t| t.old.as_ref()))
    }

    // ---- pictures that arrive later ----

    /// The pictures slide `i` needs to be drawn: those on the slide, its layout and its master
    /// (not the master's other layouts). Sound and video are left out: the page streams them.
    /// Each is `[number, name, content type, holds bytes]`.
    pub fn slide_media(&mut self, i: usize) -> Value {
        let ids = self.needs_of(i);
        let list: Vec<Value> = ids
            .iter()
            .filter_map(|&id| self.doc.media.iter().find(|m| m.id.0 == id))
            .map(|m| json!([m.id.0, m.name, m.content_type, !m.data.is_empty()]))
            .collect();
        Value::Array(list)
    }

    /// A picture arrives: media item `id`'s bytes. Returns false for an unknown item.
    pub fn set_media(&mut self, id: u32, bytes: Vec<u8>) -> bool {
        let Some(item) = self.doc.media.iter_mut().find(|m| m.id.0 == id) else { return false };
        item.data = Arc::new(bytes);
        // The slide on screen uses it: draw it again, now with the picture.
        let slide = self.state.slide;
        if self.needs_of(slide).contains(&id) {
            self.key = None;
            self.backdrop = None;
        }
        true
    }

    fn needs_of(&mut self, i: usize) -> Vec<u32> {
        if let Some(v) = self.needs.get(&i) {
            return v.clone();
        }
        let mut ids = BTreeSet::new();
        if let Some(slide) = self.doc.slides.get(i) {
            let mut take = |v: Result<Value, serde_json::Error>| {
                if let Ok(v) = v {
                    media_refs(&v, &mut ids);
                }
            };
            take(serde_json::to_value(&slide.shapes));
            take(serde_json::to_value(&slide.background));
            if let Some((master, layout)) = self.doc.master_for(slide) {
                take(serde_json::to_value(&master.shapes));
                take(serde_json::to_value(&master.background));
                if let Some(l) = layout {
                    take(serde_json::to_value(&l.shapes));
                    take(serde_json::to_value(&l.background));
                }
            }
        }
        let v: Vec<u32> = ids
            .into_iter()
            .filter(|&id| {
                self.doc.media.iter().find(|m| m.id.0 == id).is_some_and(|m| {
                    m.link.is_none() && !m.content_type.starts_with("audio/") && !m.content_type.starts_with("video/")
                })
            })
            .collect();
        self.needs.insert(i, v.clone());
        v
    }

    /// The pictures slide `i` still waits for.
    fn missing(&mut self, i: usize) -> Vec<u32> {
        let need = self.needs_of(i);
        need.into_iter().filter(|&id| self.doc.media.iter().any(|m| m.id.0 == id && m.data.is_empty())).collect()
    }

    /// Events for the page since the last call: media to play, pause or stop, links to open, the end.
    pub fn take_events(&mut self) -> Vec<Value> {
        std::mem::take(&mut self.events)
    }

    /// The bytes and content type of embedded media item `id`.
    pub fn media(&self, id: u32) -> Option<(&[u8], &str)> {
        self.doc.media.iter().find(|m| m.id.0 == id).map(|m| (m.data.as_slice(), m.content_type.as_str()))
    }

    /// The page reports what a voice is doing.
    pub fn media_state(&mut self, id: u32, voice: Voice) {
        if voice == Voice::Stopped && !self.voices.contains_key(&id) {
            self.voice_state.remove(&id);
        } else {
            self.voice_state.insert(id, voice);
        }
    }

    // ---- input ----

    /// Next (click, →, space): finish the playing step, else play the next one, else go on.
    pub fn next(&mut self, now: f64) {
        if self.hold.is_some() {
            return;
        }
        self.begin(now);
        if self.state.ended {
            return;
        }
        let a = self.state.next(&self.doc);
        self.apply(a, now);
    }

    /// Back (←): undo the last step, else the previous slide fully built.
    pub fn prev(&mut self, now: f64) {
        if self.hold.is_some() {
            return;
        }
        self.begin(now);
        let a = self.state.prev(&self.doc);
        self.apply(a, now);
    }

    /// Jump to slide `index` (hidden slides too).
    pub fn goto(&mut self, index: usize, now: f64) {
        if self.hold.is_some() {
            return;
        }
        self.begin(now);
        let a = self.state.goto(&self.doc, index);
        self.apply(a, now);
    }

    /// A click at (`fx`, `fy`), fractions of the slide's width and height: a media clip toggles,
    /// a link or a triggered animation acts, anything else advances the show.
    pub fn click(&mut self, fx: f64, fy: f64, now: f64) {
        if self.hold.is_some() {
            return;
        }
        self.begin(now);
        if self.state.ended {
            return;
        }
        let (sw, sh) = slide_wh(&self.doc);
        let (x, y) = (fx * sw, fy * sh);
        if let Some((id, rect, clip)) = self.media_at(x, y) {
            self.media_event("toggle", id.0, &clip, Some(rect), false);
            self.voices.insert(id.0, clip);
            return;
        }
        let under = self.under(x, y, now);
        if let Some(Pick::Text(link)) = &under.pick {
            let last = self.last_viewed;
            match self.state.follow_link(&self.doc, link, last) {
                LinkJump::Show(a) => self.apply(a, now),
                LinkJump::Open(url) => self.events.push(json!({"type": "open", "url": url})),
                LinkJump::Exit => self.state.ended = true,
                LinkJump::None => {}
            }
            return;
        }
        self.tl();
        let last = self.last_viewed;
        let click = match &self.tl {
            Some((_, tl)) => self.state.click(&self.doc, tl, &under.shapes, &|id| under.visible(id), now, last),
            None => Click::None,
        };
        match click {
            Click::Show(a) => self.apply(a, now),
            Click::Open(url) => self.events.push(json!({"type": "open", "url": url})),
            Click::Exit => self.state.ended = true,
            Click::Animated | Click::None => {}
        }
    }

    /// Whether a click at (`fx`, `fy`) would act on something (a link, a media clip or a
    /// triggered animation), for the pointer's look.
    pub fn pointer(&mut self, fx: f64, fy: f64, now: f64) -> bool {
        if self.state.ended {
            return false;
        }
        let (sw, sh) = slide_wh(&self.doc);
        let (x, y) = (fx * sw, fy * sh);
        self.media_at(x, y).is_some() || self.under(x, y, now).pick.is_some()
    }

    // ---- the clock ----

    /// Draw the first slide as it looks before anything plays, without starting the show's
    /// clock: the page can do the slow first drawing while it loads, and start the show later.
    pub fn prepare(&mut self, width: u32) {
        if !self.started {
            let size = self.size_for(width);
            self.draw_slide(self.step_start, size);
        }
    }

    /// Advance the show to `now` (seconds) and draw the picture for a canvas `width` pixels wide.
    /// Returns whether the picture changed.
    pub fn frame(&mut self, now: f64, width: u32) -> bool {
        self.begin(now);
        if !self.state.ended && !self.ready(now) {
            return false;
        }
        self.update(now);
        if self.state.ended {
            return false;
        }
        // In GPU mode a frame that moves is drawn at most MOTION_WIDTH wide and scaled up by the
        // GPU; the still picture it comes to rest on is drawn at full size.
        let moving = self.trans.is_some() || self.state.playing || self.state.trigger_playing();
        let size = if self.gpu && moving { self.size_for(width.min(MOTION_WIDTH)) } else { self.size_for(width) };
        if !self.gpu && self.trans.as_ref().is_some_and(|t| t.old.as_ref().is_some_and(|o| (o.width, o.height) != size)) {
            // The canvas changed size during the transition: skip the rest of it.
            self.trans = None;
        }
        let changed = self.draw_slide(now, size);
        self.gpu_p = None;
        if self.trans.is_some() {
            let morph = self.trans.as_ref().is_some_and(|t| t.kind == "morph" && t.from.is_some_and(|f| f != self.state.slide));
            if self.gpu && !morph {
                // The page draws the layers from the pictures; nothing is composited here.
                if let Some(p) = self.gpu_transition(now, size) {
                    self.trans_frame = None;
                    self.gpu_p = Some(p);
                    self.gpu_shown = true;
                    return true;
                }
            } else if let Some(img) = self.draw_transition(now, size) {
                self.trans_frame = Some(img);
                self.trans_frame_id = self.new_id();
                return true;
            }
            self.trans = None;
        }
        let was_transition = self.trans_frame.take().is_some() || std::mem::take(&mut self.gpu_shown);
        changed || was_transition
    }

    /// Whether the current slide has its pictures. If not, it waits: the slide left behind stays
    /// on screen, nothing runs, a `need` event names the missing pictures once, and when they are
    /// all there the slide's clocks start over from that moment (`ready` event).
    fn ready(&mut self, now: f64) -> bool {
        let slide = self.state.slide;
        let missing = self.missing(slide);
        if !missing.is_empty() {
            self.hold.get_or_insert(now);
            if self.need_sent != Some(slide) {
                self.need_sent = Some(slide);
                let names: Vec<&str> =
                    missing.iter().filter_map(|&id| self.doc.media.iter().find(|m| m.id.0 == id)).map(|m| m.name.as_str()).collect();
                self.events.push(json!({"type": "need", "slide": slide, "media": missing, "names": names}));
            }
            return false;
        }
        if let Some(since) = self.hold.take() {
            let waited = (now - since).max(0.0);
            self.slide_start += waited;
            self.step_start += waited;
            self.step_end += waited;
            if let Some(t) = self.trans.as_mut() {
                t.start += waited;
            }
            self.key = None;
            self.events.push(json!({"type": "ready", "slide": slide, "waited": waited}));
        }
        self.need_sent = None;
        true
    }

    /// Get a GPU transition's pictures ready; its progress at `now`, or none when it is over.
    fn gpu_transition(&mut self, now: f64, size: (u32, u32)) -> Option<f64> {
        let idx = self.state.slide;
        let (sw, _) = slide_wh(&self.doc);
        let (kind, option, from, p) = {
            let tr = self.trans.as_ref()?;
            (tr.kind.clone(), tr.option.clone(), tr.from, ((now - tr.start) / tr.dur.max(0.01)).clamp(0.0, 1.0))
        };
        if p >= 1.0 {
            return None;
        }
        let opts = RenderOpts { scale: f64::from(size.0) / sw, size: Some(size), ..Default::default() };
        if web_pptx_player_anim::uses_slide_parts(&kind, &option) {
            if self.trans.as_ref().is_some_and(|t| t.parts.is_none()) {
                let rendered = SlideParts::render(&self.doc, from, idx, &opts);
                let ids = [self.new_id(), self.new_id(), self.new_id(), self.new_id()];
                if let Some(t) = self.trans.as_mut() {
                    t.parts = Some(rendered);
                    t.parts_ids = ids;
                }
            }
        } else if self.trans.as_ref().is_some_and(|t| t.old.is_none())
            && let Some(prev) = from
        {
            // The slide left behind was never drawn here: show it fully built.
            let tl = ShowState::timeline(&self.doc, prev);
            let img = render_frame(&self.doc, prev, &tl, tl.steps(), 0.0, size, &[], &[], &[], None);
            let id = self.new_id();
            if let Some(t) = self.trans.as_mut() {
                t.old = Some(img);
                t.old_id = id;
            }
        }
        Some(p)
    }

    /// Whether the picture changes by itself (an animation, a transition or a timed advance is
    /// running), so the page keeps asking for frames.
    pub fn busy(&self) -> bool {
        !self.state.ended
            && (self.state.playing || self.state.trigger_playing() || self.trans.is_some() || self.state.advance_after(&self.doc).is_some())
    }

    fn begin(&mut self, now: f64) {
        if self.started {
            return;
        }
        self.started = true;
        self.slide_start = now;
        self.step_start = now;
        self.step_end = now;
        self.after_enter(now);
    }

    fn tl(&mut self) -> &Timeline {
        let i = self.state.slide;
        if self.tl.as_ref().is_some_and(|(k, _)| *k != i) {
            self.tl = None;
        }
        let doc = &self.doc;
        &self.tl.get_or_insert_with(|| (i, ShowState::timeline(doc, i))).1
    }

    fn update(&mut self, now: f64) {
        self.tl();
        if let Some((_, tl)) = &self.tl {
            self.state.tick(tl, now);
        }
        if self.trans.as_ref().is_some_and(|t| now - t.start >= t.dur.max(0.01)) {
            self.trans = None;
        }
        let mut actions = vec![];
        if self.state.playing {
            let step = self.state.step;
            if now - self.step_start >= self.tl().step_duration(step) {
                actions.push(self.state.step_done(&self.doc));
                self.step_end = now;
            }
        } else if self.trans.is_none() && !self.state.ended {
            let idle = now - self.step_end.max(self.slide_start);
            if self.state.auto_advance_due(&self.doc, idle) {
                actions.push(self.state.next(&self.doc));
            }
        }
        for a in actions {
            self.apply(a, now);
        }
        if self.state.playing {
            let step = self.state.step;
            self.cue_media(step, now - self.step_start);
        }
        self.show_media();
        self.run_media_cues();
        self.clip_visibility(now);
        if self.state.ended {
            if !self.end_sent {
                self.end_sent = true;
                self.trans = None;
                self.events.push(json!({"type": "end"}));
            }
        } else {
            self.end_sent = false;
        }
    }

    fn apply(&mut self, a: ShowAction, now: f64) {
        match a {
            ShowAction::PlayStep(k) => {
                self.step_start = now;
                self.media_clock = Some((k, f64::NEG_INFINITY));
                self.media_auto = false;
            }
            ShowAction::FinishStep(n) => {
                // A step cut short by a click still sets off the media it holds.
                self.cue_media(n, f64::INFINITY);
                self.step_end = now;
            }
            ShowAction::StepBack(_) => {
                self.media_clock = None;
                self.step_end = now;
            }
            ShowAction::Slide(i) => self.enter_slide(i, now),
            ShowAction::Exit => self.state.ended = true,
            ShowAction::End | ShowAction::None => {}
        }
    }

    fn enter_slide(&mut self, i: usize, now: f64) {
        let shown = self.slide_frame.take();
        let shown_id = self.slide_frame_id;
        let from = shown.as_ref().map(|(s, _)| *s);
        if from != Some(i) {
            self.last_viewed = from;
        }
        // Going back plays the transition the slide left behind came in with, reversed.
        let back = self.state.backward && self.state.slide == i && from.is_some_and(|f| f != i);
        let (kind, option, dur) = self
            .doc
            .slides
            .get(if back { from.unwrap_or(i) } else { i })
            .and_then(|s| s.transition.as_ref())
            .map(|t| (t.kind.clone(), t.option.clone(), f64::from(t.duration_ms) / 1000.0))
            .unwrap_or(("none".into(), String::new(), 0.0));
        // A Morph from the old slide to the new one is the reversed Morph.
        let reverse = back && kind != "morph";
        self.trans = (kind != "none" && dur > 0.0 && !self.doc.show.without_animation).then(|| Trans {
            from,
            kind,
            option,
            start: now,
            dur,
            reverse,
            old: shown.map(|(_, img)| img),
            old_id: shown_id,
            parts: None,
            parts_ids: [0; 4],
        });
        self.trans_frame = None;
        self.key = None;
        self.slide_start = now;
        self.step_start = now;
        self.step_end = now;
        self.media_clock = None;
        self.after_enter(now);
    }

    /// A slide that begins With/After Previous: its first step starts when the transition is over.
    fn after_enter(&mut self, now: f64) {
        if self.state.playing {
            self.step_start = self.trans.as_ref().map_or(now, |t| now.max(t.start + t.dur));
            self.media_clock = Some((self.state.step, f64::NEG_INFINITY));
            self.media_auto = true;
        }
    }

    // ---- media ----

    /// Queue the media effects (Play, Pause, Stop) of main step `step` reached since the last
    /// call, up to `t` seconds into the step.
    fn cue_media(&mut self, step: usize, t: f64) {
        let Some((k, from)) = self.media_clock else { return };
        if k != step {
            self.media_clock = None;
            return;
        }
        let slide = self.state.slide;
        let cues = self.tl().media_cues(step, from, t);
        let auto = self.media_auto;
        let effects: Vec<(ShapeId, String, bool)> = cues
            .iter()
            .filter_map(|e| self.doc.slides.get(slide).and_then(|s| s.animations.get(e.anim)).map(|a| (e.shape, a.effect.clone(), auto)))
            .collect();
        self.media_cues.extend(effects);
        self.media_clock = if t.is_finite() { Some((k, t)) } else { None };
    }

    /// On a new slide: media from the previous slide stops unless it plays across slides, the
    /// slide's transition sound and its automatic media start. Everything stops at the end.
    fn show_media(&mut self) {
        let cur = if self.state.ended { None } else { Some(self.state.slide) };
        if self.media_slide == Some(cur) {
            return;
        }
        self.media_slide = Some(cur);
        let (sound, sound_loop, stop_previous) = match cur.and_then(|i| self.doc.slides.get(i)).and_then(|s| s.transition.as_ref()) {
            Some(t) => (t.sound, t.sound_loop, t.stop_sound),
            None => (None, false, false),
        };
        let transition_sound_on = self.voice_state.get(&TRANSITION_SOUND) == Some(&Voice::Playing);
        let keep: Vec<u32> = match cur {
            Some(i) => self
                .voices
                .iter()
                .filter(|(id, clip)| **id != TRANSITION_SOUND && carries_over(clip, &self.doc, ShapeId(**id), i))
                .map(|(id, _)| *id)
                // A transition sound plays to its end, unless the new slide has its own.
                .chain((sound.is_none() && !stop_previous && transition_sound_on).then_some(TRANSITION_SOUND))
                .collect(),
            None => vec![],
        };
        let stop: Vec<u32> = self.voices.keys().copied().filter(|id| !keep.contains(id)).collect();
        for id in stop {
            self.stop_voice(id);
        }
        // The slide's sound and video shapes, so the page can put controls on them before they play.
        let clips: Vec<Value> = match cur {
            Some(i) => slide_media(&self.doc, i)
                .into_iter()
                .filter(|(id, ..)| !shape_hidden(&self.doc, i, *id))
                .map(|(id, rect, clip)| self.media_json("clip", id.0, &clip, Some(rect), false))
                .collect(),
            None => vec![],
        };
        self.events.push(json!({"type": "clips", "slide": cur, "clips": clips}));
        self.clip_shown.clear();
        if let Some(media) = sound {
            let clip = MediaClip { media, volume: 1.0, loop_play: sound_loop, ..Default::default() };
            self.play(TRANSITION_SOUND, &clip, None, true);
        }
        if let Some(i) = cur {
            for (id, rect, clip) in slide_media(&self.doc, i) {
                if clip.autoplay && !keep.contains(&id.0) {
                    self.play(id.0, &clip, Some(rect), true);
                }
            }
        }
    }

    /// Carry out the media effects the steps set off: Play starts from the beginning unless the
    /// clip is already playing, Pause toggles, Stop stops.
    fn run_media_cues(&mut self) {
        let slide = self.state.slide;
        for (id, effect, auto) in std::mem::take(&mut self.media_cues) {
            let Some(clip) = find_clip(&self.doc, id, Some(slide)) else { continue };
            let rect = media_rect(&self.doc, slide, id);
            match effect.as_str() {
                "pause" => {
                    self.media_event("toggle", id.0, &clip, rect, false);
                    self.voices.insert(id.0, clip);
                }
                "stop" => self.stop_voice(id.0),
                _ if self.voice_state.get(&id.0) == Some(&Voice::Playing) => {}
                _ => self.play(id.0, &clip, rect, auto),
            }
        }
    }

    /// `auto`: started by the slide appearing (the clip's "start automatically", or a transition
    /// sound), not by a click or an animation step. The page may hold such a video until the viewer
    /// starts it.
    fn play(&mut self, id: u32, clip: &MediaClip, rect: Option<Xfrm>, auto: bool) {
        self.media_event("play", id, clip, rect, auto);
        self.voices.insert(id, clip.clone());
    }

    fn stop_voice(&mut self, id: u32) {
        self.voices.remove(&id);
        self.voice_state.remove(&id);
        self.events.push(json!({"type": "stop", "id": id}));
    }

    /// A media event for the page: what to play (`media`, an embedded item; `link`, an external
    /// file), where (`rect`, fractions of the slide; none for sound only) and how.
    fn media_event(&mut self, kind: &str, id: u32, clip: &MediaClip, rect: Option<Xfrm>, auto: bool) {
        let ev = self.media_json(kind, id, clip, rect, auto);
        self.events.push(ev);
    }

    fn media_json(&self, kind: &str, id: u32, clip: &MediaClip, rect: Option<Xfrm>, auto: bool) -> Value {
        let (sw, sh) = slide_wh(&self.doc);
        let item = self.doc.media(clip.media);
        let rect = rect.map(|x| [x.x / sw, x.y / sh, x.w / sw, x.h / sh]);
        json!({
            "type": kind, "id": id, "media": clip.media.0, "name": item.map(|m| m.name.as_str()).unwrap_or(""),
            "contentType": item.map(|m| m.content_type.as_str()).unwrap_or(""),
            "link": item.and_then(|m| m.link.as_deref()),
            "video": clip.video, "rect": rect, "crop": clip.crop, "poster": clip.poster.map(|p| p.0), "auto": auto,
            "posterName": clip.poster.and_then(|p| self.doc.media(p)).map(|m| m.name.as_str()),
            "volume": clip.volume, "loop": clip.loop_play, "rewind": clip.rewind, "fullScreen": clip.full_screen,
            "trimStart": clip.trim_start_ms, "trimEnd": clip.trim_end_ms, "fadeIn": clip.fade_in_ms, "fadeOut": clip.fade_out_ms,
            "hideWhenStopped": clip.hide_while_not_playing,
        })
    }

    /// Tell the page when a media shape on the current slide appears or disappears: an entrance or
    /// exit animation, or a clip hidden while it isn't playing (`clipShown`).
    fn clip_visibility(&mut self, now: f64) {
        if self.state.ended {
            return;
        }
        let i = self.state.slide;
        let media: Vec<(ShapeId, MediaClip)> =
            slide_media(&self.doc, i).into_iter().filter(|(id, ..)| !shape_hidden(&self.doc, i, *id)).map(|(id, _, c)| (id, c)).collect();
        if media.is_empty() {
            return;
        }
        self.tl();
        let Some((_, tl)) = &self.tl else { return };
        let (step, plays, stamps) = (self.state.step, self.state.trigger_plays(), self.state.trigger_stamps());
        let t = if self.state.playing { now - self.step_start } else { 0.0 };
        let changes: Vec<(u32, bool)> = media
            .iter()
            .filter_map(|(id, clip)| {
                let a = tl.state_ordered(*id, None, step, t, &plays, &stamps);
                let shown = a.visible && a.opacity > 0.0 && !clip.hidden_during_show(self.voice_live(id.0));
                (self.clip_shown.get(&id.0) != Some(&shown)).then_some((id.0, shown))
            })
            .collect();
        for (id, shown) in changes {
            self.clip_shown.insert(id, shown);
            self.events.push(json!({"type": "clipShown", "id": id, "shown": shown}));
        }
    }

    fn voice_live(&self, id: u32) -> bool {
        matches!(self.voice_state.get(&id), Some(Voice::Playing | Voice::Paused))
    }

    /// Media on slide `idx` that the picture leaves out now.
    fn hidden_media(&self, idx: usize) -> Vec<ShapeId> {
        slide_media(&self.doc, idx).into_iter().filter(|(id, _, clip)| clip.hidden_during_show(self.voice_live(id.0))).map(|m| m.0).collect()
    }

    /// The topmost media shape at (`x`, `y`) in slide points.
    fn media_at(&self, x: f64, y: f64) -> Option<(ShapeId, Xfrm, MediaClip)> {
        let hidden = self.hidden_media(self.state.slide);
        slide_media(&self.doc, self.state.slide)
            .into_iter()
            .rev()
            .find(|(id, r, _)| !hidden.contains(id) && r.x <= x && x <= r.x + r.w && r.y <= y && y <= r.y + r.h)
    }

    // ---- hit testing ----

    /// What is under (`x`, `y`) on the shown slide (slide points): the slide's shapes with their
    /// animation state, and what a click there acts on.
    fn under(&mut self, x: f64, y: f64, now: f64) -> Under {
        let i = self.state.slide;
        if self.links.as_ref().is_none_or(|(s, ..)| *s != i) {
            let placed = web_pptx_player_render::place_slide(&self.doc, i);
            self.links = Some((i, placed.links, placed.shapes));
        }
        self.tl();
        let (Some((_, tl)), Some((_, links, shapes))) = (&self.tl, &self.links) else { return Under::default() };
        let (step, plays, stamps) = (self.state.step, self.state.trigger_plays(), self.state.trigger_stamps());
        let t = if self.state.playing { now - self.step_start } else { 0.0 };
        let states: Vec<AnimState> = shapes.iter().map(|s| tl.state_ordered(s.id, None, step, t, &plays, &stamps)).collect();
        let point_for = |i: usize| hit_point((x, y), shapes, &states, i);
        let hits: Vec<HitShape> = shapes
            .iter()
            .enumerate()
            .map(|(i, s)| {
                let under_pointer = point_for(i).is_some_and(|(x, y)| s.rect.x0 <= x && x <= s.rect.x1 && s.rect.y0 <= y && y <= s.rect.y1);
                HitShape { id: s.id, parent: s.parent, is_group: s.is_group, link: s.link.as_ref().map(|l| l.action.clone()), under_pointer }
            })
            .collect();
        let visible: Vec<bool> = states.iter().map(|a| a.visible && a.opacity > 0.0).collect();
        let mut under = Under { shapes: hits, visible, pick: None };
        let shown = |id: ShapeId| under.visible(id);
        // A hyperlink in text applies when its shape is the one on top.
        let top = self.state.top(&self.doc, tl, &under.shapes, &shown);
        let text = links.iter().rev().filter(|l| l.text).find(|l| {
            let Some(i) = shapes.iter().position(|s| s.id == l.shape) else { return false };
            let Some((x, y)) = point_for(i) else { return false };
            if !(l.rect.x0 <= x && x <= l.rect.x1 && l.rect.y0 <= y && y <= l.rect.y1) {
                return false;
            }
            let mut at = top;
            (0..=under.shapes.len()).any(|_| match at.and_then(|k| under.shapes.get(k)) {
                Some(h) if h.id == l.shape => true,
                Some(h) => {
                    at = h.parent;
                    false
                }
                None => false,
            })
        });
        under.pick = match text {
            Some(l) => Some(Pick::Text(l.link.clone())),
            None => self.state.target(&self.doc, tl, &under.shapes, &shown).map(|_| Pick::Shape),
        };
        under
    }

    // ---- drawing ----

    /// Draw the current slide when its picture changed. Returns whether it did.
    fn draw_slide(&mut self, now: f64, size: (u32, u32)) -> bool {
        let idx = self.state.slide;
        let step = self.state.step;
        let in_transition = self.trans.is_some();
        // A main step or a triggered animation is running: the picture changes every frame.
        // During the transition the slide holds still; its first step starts after it.
        let animating = (self.state.playing || self.state.trigger_playing()) && !in_transition;
        let t = if self.state.playing && !in_transition { (now - self.step_start).max(0.0) } else { 0.0 };
        let plays = self.state.trigger_plays();
        let stamps = self.state.trigger_stamps();
        let hidden = self.hidden_media(idx);
        let key = Key { slide: idx, step, playing: self.state.playing, size, hidden, plays: plays.iter().map(|p| (p.trigger, p.step)).collect() };
        if !animating && self.key.as_ref() == Some(&key) && self.slide_frame.as_ref().is_some_and(|(s, _)| *s == idx) {
            return false;
        }
        if animating {
            self.ensure_backdrop(idx, size);
        }
        self.tl();
        let Some((_, tl)) = &self.tl else { return false };
        let back = if animating { self.backdrop.as_ref().map(|(_, _, img)| img) } else { None };
        let img = render_frame(&self.doc, idx, tl, step, t, size, &key.hidden, &plays, &stamps, back);
        self.slide_frame = Some((idx, img));
        self.slide_frame_id = self.new_id();
        self.key = Some(key);
        true
    }

    /// The backdrop of slide `idx` at `size`: animation frames draw only the slide's own shapes
    /// over it (a full-slide picture with an effect in the layout would otherwise be drawn again
    /// on every frame).
    fn ensure_backdrop(&mut self, idx: usize, size: (u32, u32)) {
        if self.backdrop.as_ref().is_some_and(|(s, z, _)| *s == idx && *z == size) {
            return;
        }
        let (sw, _) = slide_wh(&self.doc);
        let opts = RenderOpts { scale: f64::from(size.0) / sw, size: Some(size), ..Default::default() };
        let img = web_pptx_player_render::render_slide_part(&self.doc, idx, SlidePart::Backdrop, &opts);
        self.backdrop = Some((idx, size, img));
    }

    /// The transition frame at `now`, or none when the transition is over.
    fn draw_transition(&mut self, now: f64, size: (u32, u32)) -> Option<Image> {
        let idx = self.state.slide;
        let (sw, sh) = slide_wh(&self.doc);
        let (kind, option, from, reverse, p) = {
            let tr = self.trans.as_ref()?;
            let p = ((now - tr.start) / tr.dur.max(0.01)).clamp(0.0, 1.0);
            (tr.kind.clone(), tr.option.clone(), tr.from, tr.reverse, p)
        };
        if p >= 1.0 {
            return None;
        }
        let scale = f64::from(size.0) / sw;
        if kind == "morph"
            && let Some(from) = from
            && from != idx
        {
            let hidden = self.hidden_media(idx);
            self.tl();
            let Some((_, tl)) = &self.tl else { return None };
            let (a, b) = (self.doc.slides.get(from)?, self.doc.slides.get(idx)?);
            let hidden_b = |id: ShapeId| {
                let st = state_for(tl, id, 0, 0.0, &[], &[]);
                !st.visible || st.opacity <= 0.0 || hidden.contains(&id)
            };
            let m = web_pptx_player_anim::morph_frame(&self.doc, a, b, p, &hidden_b);
            let f = |id: ShapeId| ShapeState { opacity: m.opacity_of(id), ..Default::default() };
            let opts = RenderOpts { scale, size: Some(size), state: Some(&f), ..Default::default() };
            let text: Vec<TextMorph> =
                m.text.iter().map(|x| TextMorph { old: x.old, new: x.new, from: x.from, to: x.to, chars: x.chars, t: m.mix }).collect();
            let paths: Vec<PathMorph> =
                m.paths.iter().map(|x| PathMorph { id: x.id, from: x.from.clone(), from_box: x.from_box, to_box: x.to_box, t: m.mix }).collect();
            return Some(web_pptx_player_render::render_blend(&self.doc, (from, idx), m.mix, &m.shapes, &text, &paths, &opts));
        }
        let parts = web_pptx_player_anim::uses_slide_parts(&kind, &option);
        let opts = RenderOpts { scale, size: Some(size), ..Default::default() };
        if parts && self.trans.as_ref().is_some_and(|t| t.parts.is_none()) {
            let rendered = SlideParts::render(&self.doc, from, idx, &opts);
            if let Some(t) = self.trans.as_mut() {
                t.parts = Some(rendered);
            }
        }
        if !parts
            && self.trans.as_ref().is_some_and(|t| t.old.is_none())
            && let Some(prev) = from
        {
            // The slide left behind was never drawn here: show it fully built.
            let tl = ShowState::timeline(&self.doc, prev);
            let img = render_frame(&self.doc, prev, &tl, tl.steps(), 0.0, size, &[], &[], &[], None);
            if let Some(t) = self.trans.as_mut() {
                t.old = Some(img);
            }
        }
        let layers = transition_layers(&kind, &option, reverse, p, sw / sh);
        let tr = self.trans.as_ref()?;
        let (_, new) = self.slide_frame.as_ref()?;
        Some(web_pptx_player_render::composite_transition(tr.old.as_ref(), new, tr.parts.as_ref(), &layers))
    }
}

/// The slide size in points, never zero or NaN.
fn slide_wh(doc: &Presentation) -> (f64, f64) {
    let side = |v: f64| if v.is_finite() && v > 0.0 { v } else { 1.0 };
    (side(doc.slide_size.width), side(doc.slide_size.height))
}

/// A shape's animation state at `step`, `t` seconds in, as the renderer takes it.
fn state_for(tl: &Timeline, id: ShapeId, step: usize, t: f64, plays: &[TriggerPlay], stamps: &[StepStamp]) -> ShapeState {
    let a = tl.state_ordered(id, None, step, t, plays, stamps);
    ShapeState {
        visible: a.visible,
        opacity: a.opacity,
        offset: web_pptx_player_geom::Vec2::new(a.offset_x, a.offset_y),
        scale: (a.scale_x, a.scale_y),
        rotate: a.rotate,
        clip: a.clip,
        tint: a.tint,
        paras: tl
            .paragraph_targets(id)
            .into_iter()
            .map(|p| {
                let a = tl.state(id, Some(p), step, t);
                (p, ParaState { visible: a.visible, opacity: a.opacity, offset: web_pptx_player_geom::Vec2::new(a.offset_x, a.offset_y) })
            })
            .collect(),
    }
}

/// Slide `idx` at `step`, `t` seconds into it, with `hidden` shapes left out. With a `backdrop`
/// (of this slide, at this size), only the slide's own shapes are rendered, over it.
#[allow(clippy::too_many_arguments)]
fn render_frame(
    doc: &Presentation,
    idx: usize,
    tl: &Timeline,
    step: usize,
    t: f64,
    size: (u32, u32),
    hidden: &[ShapeId],
    plays: &[TriggerPlay],
    stamps: &[StepStamp],
    backdrop: Option<&Image>,
) -> Image {
    let f = |id: ShapeId| {
        let mut st = state_for(tl, id, step, t, plays, stamps);
        if hidden.contains(&id) {
            st.visible = false;
        }
        st
    };
    let (sw, _) = slide_wh(doc);
    let opts = RenderOpts { scale: f64::from(size.0) / sw, size: Some(size), state: Some(&f), ..Default::default() };
    match backdrop {
        Some(back) => over(back, &web_pptx_player_render::render_slide_part(doc, idx, SlidePart::Content, &opts)),
        None => web_pptx_player_render::render_slide(doc, idx, &opts),
    }
}

/// `top` laid over `back` (premultiplied RGBA of the same size; `top` alone otherwise).
fn over(back: &Image, top: &Image) -> Image {
    if back.width != top.width || back.height != top.height || back.pixels.len() != top.pixels.len() {
        return top.clone();
    }
    let mut pixels = Vec::with_capacity(top.pixels.len());
    for (b, t) in back.pixels.chunks_exact(4).zip(top.pixels.chunks_exact(4)) {
        let k = 255 - u32::from(t[3]);
        for i in 0..4 {
            pixels.push((u32::from(t[i]) + (u32::from(b[i]) * k + 127) / 255).min(255) as u8);
        }
    }
    Image { width: top.width, height: top.height, pixels }
}

/// The layers of a transition at progress `p`. Reversed (going back), it runs from its end to its
/// start, so the slide being left plays the new slide's part and the slide coming back the old's.
fn transition_layers(kind: &str, option: &str, reverse: bool, p: f64, aspect: f64) -> Vec<Layer> {
    if !reverse {
        return web_pptx_player_anim::transition_frame(kind, option, p, aspect);
    }
    let mut layers = web_pptx_player_anim::transition_frame(kind, option, 1.0 - p, aspect);
    for l in &mut layers {
        l.source = match l.source {
            Source::Old => Source::New,
            Source::New => Source::Old,
            Source::OldBack => Source::NewBack,
            Source::NewBack => Source::OldBack,
            Source::OldContent => Source::NewContent,
            Source::NewContent => Source::OldContent,
            s @ (Source::Black | Source::White) => s,
        };
    }
    layers
}

/// What a click on the pointer's spot acts on.
#[derive(Clone)]
enum Pick {
    /// A hyperlink in text.
    Text(Hyperlink),
    /// A shape with an action or a triggered animation.
    Shape,
}

/// The slide's shapes at the pointer, for [`ShowState::click`].
#[derive(Default)]
struct Under {
    shapes: Vec<HitShape>,
    /// Whether each of `shapes` is shown now (an animation may have hidden it).
    visible: Vec<bool>,
    pick: Option<Pick>,
}

impl Under {
    fn visible(&self, id: ShapeId) -> bool {
        self.shapes.iter().zip(&self.visible).find(|(h, _)| h.id == id).is_none_or(|(_, v)| *v)
    }
}

/// A slide-space point in a shape's own coordinates, its animation undone.
fn hit_point(point: (f64, f64), shapes: &[PlacedShape], states: &[AnimState], index: usize) -> Option<(f64, f64)> {
    let shape = shapes.get(index)?;
    let state = *states.get(index)?;
    let center = (shape.rect.center().x, shape.rect.center().y);
    if state.scale_x.abs() <= f64::EPSILON || state.scale_y.abs() <= f64::EPSILON {
        return None;
    }
    let (x, y) = (point.0 - center.0 - state.offset_x, point.1 - center.1 - state.offset_y);
    let angle = -state.rotate.to_radians();
    let (x, y) = (x * angle.cos() - y * angle.sin(), x * angle.sin() + y * angle.cos());
    Some((center.0 + x / state.scale_x, center.1 + y / state.scale_y))
}

/// Media shapes directly on slide `index`: (id, box in slide points, clip).
fn slide_media(doc: &Presentation, index: usize) -> Vec<(ShapeId, Xfrm, MediaClip)> {
    let Some(s) = doc.slides.get(index) else { return vec![] };
    s.shapes
        .iter()
        .filter_map(|sh| match (&sh.kind, sh.xfrm) {
            (ShapeKind::Media(m), Some(x)) => Some((sh.id, x, m.clone())),
            _ => None,
        })
        .collect()
}

/// Whether shape `id` on slide `index` is hidden (Selection pane: not in the show at all).
fn shape_hidden(doc: &Presentation, index: usize, id: ShapeId) -> bool {
    doc.slides.get(index).and_then(|s| s.shapes.iter().find(|sh| sh.id == id)).is_some_and(|sh| sh.hidden)
}

fn media_rect(doc: &Presentation, index: usize, id: ShapeId) -> Option<Xfrm> {
    slide_media(doc, index).into_iter().find(|(s, ..)| *s == id).map(|(_, x, _)| x)
}

/// The clip `id`, looked for on slide `near` first, then on every slide (inside groups too).
fn find_clip(doc: &Presentation, id: ShapeId, near: Option<usize>) -> Option<MediaClip> {
    near.and_then(|i| clip_on(doc, i, id)).or_else(|| doc.slides.iter().find_map(|s| walk_clip(&s.shapes, id)))
}

fn clip_on(doc: &Presentation, index: usize, id: ShapeId) -> Option<MediaClip> {
    doc.slides.get(index).and_then(|s| walk_clip(&s.shapes, id))
}

fn walk_clip(shapes: &[Shape], id: ShapeId) -> Option<MediaClip> {
    shapes.iter().find_map(|s| match &s.kind {
        ShapeKind::Media(m) if s.id == id => Some(m.clone()),
        ShapeKind::Group { children, .. } => walk_clip(children, id),
        _ => None,
    })
}

/// Whether voice `id`, playing `clip`, keeps playing on slide `to`: the clip plays across slides
/// and `to` doesn't hold another clip under the same id.
fn carries_over(clip: &MediaClip, doc: &Presentation, id: ShapeId, to: usize) -> bool {
    clip.play_across_slides && clip_on(doc, to, id).is_none_or(|c| c.media == clip.media)
}

/// Load the deck's embedded fonts, so its text draws with them (as DeckCraft's engine does when
/// it opens a file). MicroType Express subsets have no TrueType or OpenType font and are skipped.
fn install_embedded_fonts(p: &Presentation) {
    let db = FontDb::global();
    let mut seen = HashSet::new();
    for font in &p.embedded_fonts {
        for id in font.faces().into_iter().flatten() {
            if !seen.insert(id) {
                continue;
            }
            let Some(item) = p.media(id) else { continue };
            let Some(sfnt) = web_pptx_player_fonts::embedded_sfnt(&item.data) else { continue };
            db.add_font(sfnt.to_vec());
        }
    }
}

/// The font families the slides' text and bullets are drawn in (theme fonts resolved), in order
/// of first use, without duplicates (as DeckCraft's engine's `used_fonts`).
fn used_fonts(p: &Presentation) -> Vec<String> {
    let mut out: Vec<String> = Vec::new();
    let mut seen: HashSet<String> = HashSet::new();
    let mut add = |f: String| {
        let f = f.trim().to_string();
        if !f.is_empty() && seen.insert(f.to_ascii_lowercase()) {
            out.push(f);
        }
    };
    for slide in &p.slides {
        let Some(ctx) = Ctx::for_slide(p, slide) else { continue };
        web_pptx_player_model::walk(&slide.shapes, &mut |s, _| {
            if let Some(body) = &s.text {
                body_fonts(&ctx, s, body, &mut add);
            }
            if let ShapeKind::Table(t) = &s.kind {
                for cell in t.rows.iter().flat_map(|r| &r.cells) {
                    body_fonts(&ctx, s, &cell.text, &mut add);
                }
            }
        });
    }
    out
}

fn body_fonts(ctx: &Ctx, s: &Shape, body: &TextBody, add: &mut dyn FnMut(String)) {
    for para in &body.paragraphs {
        if !para.runs.iter().any(|r| !r.text.trim().is_empty()) {
            continue;
        }
        for run in para.runs.iter().filter(|r| !r.text.trim().is_empty()) {
            let r = resolve::run(ctx, s, para, &run.props);
            add(resolve::font_family(ctx, &r));
        }
        let pp = resolve::para(ctx, s, para);
        if matches!(pp.bullet, Some(Bullet::Char { .. }))
            && let Some(f) = pp.bullet_font.as_deref()
        {
            add(ctx.master.theme.font(f));
        }
    }
}

/// The media item numbers `v` refers to: every `media`, `svg`, `poster` and `original` number in it
/// (a picture, its SVG version, a picture fill, a video's poster frame, a picture bullet, an
/// artistic effect's source).
fn media_refs(v: &Value, out: &mut BTreeSet<u32>) {
    match v {
        Value::Object(map) => {
            for (k, x) in map {
                if matches!(k.as_str(), "media" | "svg" | "poster" | "original")
                    && let Some(n) = x.as_u64()
                {
                    out.insert(n as u32);
                }
                media_refs(x, out);
            }
        }
        Value::Array(a) => a.iter().for_each(|x| media_refs(x, out)),
        _ => {}
    }
}
