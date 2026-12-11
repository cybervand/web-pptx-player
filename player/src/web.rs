//! The page's handle on the player (wasm-bindgen). Strings carry JSON; the page owns the canvas,
//! the clock (`performance.now()` in seconds) and the media elements.

use std::borrow::Cow;

use wasm_bindgen::Clamped;
use wasm_bindgen::prelude::*;
use web_sys::{CanvasRenderingContext2d, ImageData, OffscreenCanvasRenderingContext2d};

use crate::player::{Player, Voice};

#[wasm_bindgen]
pub struct PptxPlayer {
    p: Player,
}

#[wasm_bindgen]
impl PptxPlayer {
    /// Open a .pptx from its bytes.
    #[wasm_bindgen(constructor)]
    pub fn new(bytes: &[u8]) -> Result<PptxPlayer, JsError> {
        Player::open(bytes).map(|p| PptxPlayer { p }).map_err(|e| JsError::new(&e))
    }

    /// The deck (JSON): slide size, visited slides and their click steps, fonts.
    pub fn info(&self) -> String {
        self.p.info().to_string()
    }

    /// Where the show is (JSON).
    pub fn status(&self) -> String {
        self.p.status().to_string()
    }

    /// Draw the first slide before the show starts (its clock starts with the first `frame`).
    pub fn prepare(&mut self, width: u32) {
        self.p.prepare(width);
    }

    /// Advance to `now` (seconds) and draw for a canvas `width` pixels wide. True when the
    /// picture changed (then call `draw`).
    pub fn frame(&mut self, now: f64, width: u32) -> bool {
        self.p.frame(now, width)
    }

    /// Whether frames should keep coming (something is moving or timed).
    pub fn busy(&self) -> bool {
        self.p.busy()
    }

    /// The picture's size in pixels for a canvas `width` wide: `[width, height]`.
    pub fn size(&self, width: u32) -> Vec<u32> {
        let (w, h) = self.p.size_for(width);
        vec![w, h]
    }

    /// Put the current picture on `ctx` at (0, 0).
    pub fn draw(&self, ctx: &CanvasRenderingContext2d) -> Result<(), JsValue> {
        match self.image_data()? {
            Some(data) => ctx.put_image_data(&data, 0.0, 0.0),
            None => Ok(()),
        }
    }

    /// Put the current picture on an OffscreenCanvas's `ctx` at (0, 0): the player running in a
    /// Web Worker, drawing on a canvas the page handed over (`transferControlToOffscreen`).
    #[wasm_bindgen(js_name = drawOffscreen)]
    pub fn draw_offscreen(&self, ctx: &OffscreenCanvasRenderingContext2d) -> Result<(), JsValue> {
        match self.image_data()? {
            Some(data) => ctx.put_image_data(&data, 0.0, 0.0),
            None => Ok(()),
        }
    }

    /// GPU mode: the page draws with WebGL. Moving frames are drawn smaller (the GPU scales them
    /// up) and transitions come as layers (`transition`) instead of finished pictures.
    #[wasm_bindgen(js_name = setGpu)]
    pub fn set_gpu(&mut self, on: bool) {
        self.p.set_gpu(on);
    }

    /// The number of the picture to show (changes whenever the picture does; 0: none).
    #[wasm_bindgen(js_name = pictureId)]
    pub fn picture_id(&self) -> u32 {
        self.p.picture_id()
    }

    /// The transition to draw this frame in GPU mode (JSON), or "null": layers of triangles, each
    /// with a picture number (`tex`) or a colour, and per vertex x, y, u, v, opacity.
    pub fn transition(&self) -> String {
        self.p.transition().to_string()
    }

    /// Picture `id`: `[width, height, bytes]`, or empty when the player no longer holds it.
    #[wasm_bindgen(js_name = textureSize)]
    pub fn texture_size(&self, id: u32) -> Vec<u32> {
        self.p.texture(id).map(|i| vec![i.width, i.height, i.pixels.len() as u32]).unwrap_or_default()
    }

    /// Where picture `id`'s pixels are in the player's memory (premultiplied RGBA), for uploading
    /// without a copy: `new Uint8Array(memory.buffer, ptr, bytes)`. Valid until the next call into
    /// the player. 0 when it no longer holds the picture.
    #[wasm_bindgen(js_name = texturePtr)]
    pub fn texture_ptr(&self, id: u32) -> usize {
        self.p.texture(id).map(|i| i.pixels.as_ptr() as usize).unwrap_or(0)
    }

    fn image_data(&self) -> Result<Option<ImageData>, JsValue> {
        let Some(img) = self.p.picture() else { return Ok(None) };
        let px = straight(&img.pixels);
        ImageData::new_with_u8_clamped_array_and_sh(Clamped(&px), img.width, img.height).map(Some)
    }

    pub fn next(&mut self, now: f64) {
        self.p.next(now);
    }

    pub fn prev(&mut self, now: f64) {
        self.p.prev(now);
    }

    pub fn goto(&mut self, index: usize, now: f64) {
        self.p.goto(index, now);
    }

    /// A click at (`x`, `y`), fractions of the slide's width and height.
    pub fn click(&mut self, x: f64, y: f64, now: f64) {
        self.p.click(x, y, now);
    }

    /// Whether a click at (`x`, `y`) would act on a link, a clip or a triggered animation.
    pub fn pointer(&mut self, x: f64, y: f64, now: f64) -> bool {
        self.p.pointer(x, y, now)
    }

    /// Events since the last call (JSON array): `play`, `toggle`, `stop` (media), `open` (a
    /// link), `end`; `clips` (a new slide's sound and video shapes, each like a `play` event) and
    /// `clipShown` (one of them appears or disappears); `need` and `ready` (slide by slide).
    pub fn events(&mut self) -> String {
        serde_json::Value::Array(self.p.take_events()).to_string()
    }

    /// The bytes of embedded media item `id` (copied into a new Uint8Array).
    #[wasm_bindgen(js_name = mediaData)]
    pub fn media_data(&self, id: u32) -> Option<Vec<u8>> {
        self.p.media(id).map(|(bytes, _)| bytes.to_vec())
    }

    /// The content type of embedded media item `id`.
    #[wasm_bindgen(js_name = mediaType)]
    pub fn media_type(&self, id: u32) -> Option<String> {
        self.p.media(id).map(|(_, kind)| kind.to_string())
    }

    /// The pictures slide `index` needs (JSON): `[[number, name, content type, has bytes], ...]`.
    /// A deck opened without its pictures gets them by `setMedia`; sound and video are not
    /// listed (the page streams them from their own address).
    #[wasm_bindgen(js_name = slideMedia)]
    pub fn slide_media(&mut self, index: usize) -> String {
        self.p.slide_media(index).to_string()
    }

    /// A picture arrives: media item `id`'s bytes. A slide waiting for it is drawn once all its
    /// pictures are there.
    #[wasm_bindgen(js_name = setMedia)]
    pub fn set_media(&mut self, id: u32, bytes: Vec<u8>) -> bool {
        self.p.set_media(id, bytes)
    }

    /// The page reports a voice: 0 stopped or ended, 1 playing, 2 paused.
    #[wasm_bindgen(js_name = mediaState)]
    pub fn media_state(&mut self, id: u32, state: u8) {
        self.p.media_state(id, Voice::from_code(state));
    }
}

/// Add a font file (TTF, OTF, TTC) for slide text, before opening a deck. Returns the faces added.
#[wasm_bindgen(js_name = addFont)]
pub fn add_font(bytes: Vec<u8>) -> usize {
    Player::add_font(bytes)
}

/// The player's version.
#[wasm_bindgen]
pub fn version() -> String {
    env!("CARGO_PKG_VERSION").to_string()
}

/// The renderer gives premultiplied RGBA; a canvas takes straight alpha. Slides are opaque, so
/// this is almost always the pixels as they are.
fn straight(px: &[u8]) -> Cow<'_, [u8]> {
    if px.chunks_exact(4).all(|c| c[3] == 255) {
        return Cow::Borrowed(px);
    }
    let mut out = px.to_vec();
    for c in out.chunks_exact_mut(4) {
        let a = u32::from(c[3]);
        if a > 0 && a < 255 {
            for v in &mut c[..3] {
                *v = ((u32::from(*v) * 255 + a / 2) / a).min(255) as u8;
            }
        }
    }
    Cow::Owned(out)
}
