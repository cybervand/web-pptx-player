# Icons

Icons from [Lucide](https://lucide.dev) 1.90.0, under the ISC licence; some Lucide icons come from
the Feather project, under the MIT licence. Both are in [`LICENSE-lucide.txt`](LICENSE-lucide.txt).

- `*.svg`: the icons as Lucide draws them, with one change: their stroke colour, which Lucide
  leaves to the page (`currentColor`), is set to a colour (`../../fetch-assets.ps1`).
- `*.png`: copies of the same icons drawn by PowerPoint at 192 × 192 px, with a transparent
  background (`../../build-sample.ps1`).

The presentation uses the PNG copies of `rocket`, `headphones`, `film` and `image`, and the SVGs of
`globe` and `sparkles` (slide 6), and of `rocket` (slide 9). PowerPoint stores the SVGs on their
own, without a PNG copy beside them, so a player has to draw the SVG itself.
