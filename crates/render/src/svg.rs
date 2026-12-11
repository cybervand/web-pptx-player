//! SVG pictures (PowerPoint's `asvg:svgBlip`), drawn through craft-svg: its bounded parser over
//! usvg and its bounded renderer over resvg, at the versions the Craft apps share. Like metafiles,
//! an SVG is drawn at the size it is shown, so it stays sharp when scaled.
//!
//! craft-svg's `draw` feature draws shapes, paths, gradients and patterns. Text inside an SVG and
//! raster images embedded in one are not drawn (they need its `tree-render` feature and a font
//! database); template graphics such as logos, icons and outlined lettering are paths.

use craft_svg::tree::{self, draw, usvg};

/// The most memory one SVG may take while it is drawn.
const BUDGET: u64 = 256 << 20;

/// Whether `bytes` are an SVG document (plain or gzip-compressed SVGZ).
pub fn is_svg(bytes: &[u8]) -> bool {
    craft_svg::sniff::is_svg(bytes) || craft_svg::sniff::is_svgz(bytes)
}

/// `bytes` drawn with their longer side `side` pixels, as straight (not premultiplied) RGBA like
/// the other decoders; none when the document can't be parsed or drawn within the limits.
pub fn rasterize(bytes: &[u8], side: u32) -> Option<image::RgbaImage> {
    let tree = tree::parse(bytes, &tree::Limits::default(), &usvg::Options::default()).ok()?;
    let size = tree.size();
    let (pw, ph) = (f64::from(size.width()), f64::from(size.height()));
    if !(pw.is_finite() && ph.is_finite() && pw > 0.0 && ph > 0.0) {
        return None;
    }
    let side = f64::from(side.clamp(16, crate::MAX_SIDE));
    let k = side / pw.max(ph);
    let w = (pw * k).round().clamp(1.0, f64::from(crate::MAX_SIDE)) as u32;
    let h = (ph * k).round().clamp(1.0, f64::from(crate::MAX_SIDE)) as u32;
    let pm = draw::render(&tree, draw::tiny_skia::Transform::from_scale(k as f32, k as f32), w, h, 0, BUDGET).ok()?;
    let mut px = pm.take();
    // Premultiplied to straight.
    for p in px.as_chunks_mut::<4>().0 {
        let a = p[3] as u32;
        if a != 0 && a != 255 {
            for c in p.iter_mut().take(3) {
                *c = ((*c as u32 * 255 + a / 2) / a).min(255) as u8;
            }
        }
    }
    image::RgbaImage::from_raw(w, h, px)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_svg_draws_at_the_asked_size_with_its_colours_and_transparency() {
        let svg = br##"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 10"><rect x="0" y="0" width="10" height="10" fill="#c01010"/></svg>"##;
        assert!(is_svg(svg));
        let img = rasterize(svg, 200).expect("draws");
        assert_eq!((img.width(), img.height()), (200, 100));
        let left = img.get_pixel(50, 50).0;
        let right = img.get_pixel(150, 50).0;
        assert!(left[3] == 255 && left[0] > 120 && left[1] < 40, "the rectangle is red: {left:?}");
        assert_eq!(right[3], 0, "outside it is transparent");
    }

    #[test]
    fn what_is_not_an_svg_is_left_to_the_other_decoders() {
        assert!(!is_svg(b"\x89PNG\r\n\x1a\n"));
        assert!(rasterize(b"<svg", 64).is_none());
    }
}
