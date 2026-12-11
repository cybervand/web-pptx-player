//! web-pptx-player: plays a .pptx slide show in the browser.
//!
//! DeckCraft's renderer, show logic and .pptx reader, without its editor, window, GPU layer,
//! export formats or media decoders. The page loads this module, hands it the deck and fonts,
//! draws its pictures on a canvas and plays its sound and video with the browser's own media
//! elements. See README.md.

mod player;
#[cfg(target_arch = "wasm32")]
mod web;

fn main() {}
