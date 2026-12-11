# The sample presentation

[`web-pptx-player-sample.pptx`](web-pptx-player-sample.pptx) is a 16-slide presentation that
shows what the player plays, and tests it: fonts, text formatting, several writing systems,
colours and effects, pictures, a table, a chart, SmartArt, animations, Morph, sound, video, links
and a hidden slide. Everything in it is public domain or under an open licence.

**See it play:** build the player (`pwsh -File player/build.ps1`), serve `dist/mixed` over HTTP
(for example `python -m http.server` in that folder), and open `sample.html`.

## What's inside

Everything the presentation contains is also here as a plain file, one folder per kind, each with
a README that says where its files come from and under which licence:

| Folder | What | Licence |
| --- | --- | --- |
| [`assets/images/`](assets/images/) | Three photos: Moraine Lake, *Earthrise*, *The Blue Marble* | Public domain |
| [`assets/icons/`](assets/icons/) | Six icons, as SVG and as PNG | ISC (Lucide) |
| [`assets/audio/`](assets/audio/) | A chime, and 70 s of Grieg's *In the Hall of the Mountain King* | CC0, public domain |
| [`assets/video/`](assets/video/) | 10 s of *Big Buck Bunny* | CC BY 3.0, Blender Foundation |
| [`assets/fonts/`](assets/fonts/) | Open fonts that stand in for the Office fonts the deck names (not inside the `.pptx`; the page hands them to the player) | SIL Open Font License |

[`reference/`](reference/) has PowerPoint's own picture of every slide, at 1920 × 1080, to compare
the player with. They show each slide as it looks in the editor: every shape in place, before any
animation has run.

## The slides

| # | Slide | Tests | Clicks |
| --- | --- | --- | --- |
| 1 | Title | A photo filling the slide under a dark veil, white text | – |
| 2 | Fonts | Calibri Light, Calibri, Arial, Georgia and Consolas by name; bold and italic; accents and quotes | – |
| 3 | Text formatting and lists | Bold, italic, underline, strike-through, colour, subscript, superscript, spacing, wavy underline, highlight, alignment; numbered and bulleted lists in two levels; gradient, outline and shadow text; rotated and vertical text | – |
| 4 | Languages and writing systems | Accented Latin, Sámi, Vietnamese, Cyrillic, Greek; Arabic and Hebrew right to left; mixed direction | – |
| 5 | Colours and fills | Exact colours, linear and radial gradients, transparency, shadow, glow, soft edges, a dashed outline, a 3D bevel | – |
| 6 | Pictures, icons and a table | PNG with transparency, SVG, JPEG, a photo cropped to a circle, a rotated photo, a table with a coloured header row | – |
| 7 | Chart and SmartArt | A column chart with its data in the file, a SmartArt process | – |
| 8 | Animations | Entrance (fade, fly in, zoom after a delay), emphasis (grow, spin), a motion path, an exit, a colour change | 6 |
| 9 | Point by point | A list that comes in one point per click; emphasis on an SVG picture | 5 |
| 10, 11 | Morph | A circle, a box and a text that move, resize and change colour between two slides | – |
| 12 | Sound | A chime that starts automatically; music that starts when its speaker icon is clicked | – |
| 13 | Video | A video that starts automatically, with sound, and its poster frame | – |
| 14 | Links and buttons | A link to a web page, a link to another slide, action buttons | – |
| 15 | Hidden slide | Must not be shown, or counted | – |
| 16 | The end | Credits for the photos, music, video, icons and fonts | – |

Each slide also says at the bottom what it tests and which transition it comes in with (fade,
push, wipe, ripple, gallery, cube, curtains, fracture, vortex, Morph and others). The speaker notes
say what to check.

## How it is made

Both scripts need PowerShell 7; the second also needs Windows with PowerPoint (Microsoft 365).

1. `pwsh -File sample/fetch-assets.ps1` downloads the photos, music, video, icons and fonts, and
   prepares them with ffmpeg in Docker (smaller photos, the music excerpt, the video clip).
2. `pwsh -File sample/build-sample.ps1` has PowerPoint build the presentation from them, exports
   the reference pictures, and writes `build-log.txt`.
