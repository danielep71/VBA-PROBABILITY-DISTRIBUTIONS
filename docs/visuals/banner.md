# Project banner

![VBA Probability Distributions: densities, distribution functions, direct tails and inverses for 17 distributions, 112 worksheet functions, native Excel VBA. The standard Normal density, with the lower 5% tail below z = −1.6449 shaded.](../../assets/banner.png)

[SVG](../../assets/banner.svg) · [PNG](../../assets/banner.png)

**Alt text:** VBA Probability Distributions: densities, distribution functions,
direct tails and inverses for 17 distributions, 112 worksheet functions, native
Excel VBA. The standard Normal density, with the lower 5% tail below
z = −1.6449 shaded.

The curve is the standard Normal density, computed point by point; the shaded
area is P(Z < −1.6449) = 0.0500, the lower tail that risk measures such as a
95% value at risk read. It is an illustration, not an Excel run and not
certified accuracy.

## Dimensions and fonts

| File | Size | Use |
| --- | --- | --- |
| `assets/banner.svg` | 1600 × 400 (4:1) | Editable source; the webpage and any page that scales it. |
| `assets/banner.png` | 3200 × 800 | README and wiki; rendered from the SVG at twice its size. |

Text is set in DejaVu Sans (Arial as fallback). The colours are the palette of
the other figures: navy `#0B2A5B` fading to `#061A3A`, with `#FFFFFF`,
`#D6E4F5`, `#8EC5FF` and `#F5B942` for text and the curve.

## What the generator checks

`--verify` fails unless all of these hold:

- `docs/PUBLIC_API.txt` lists 112 `K_STATS_` functions over 17 distributions,
  the counts in the subtitle;
- the lower 5% point of the standard Normal, computed with mpmath at 40 digits,
  rounds to −1.6449, and P(Z < −1.6449) rounds to 0.0500;
- the README's alt text is the banner's description;
- every text colour has a contrast of at least 4.5:1 (WCAG AA) against both
  ends of the background; the lowest is 7.7:1.

## Display checks

Rendered and inspected at 1600 and 400 pixels wide. At 1600 every label is
legible and nothing is cropped. At 400, the width of a phone screen, the name
and the curve stay legible and the small labels do not; the alt text carries
them. The SVG and the PNG come from the same source, and `--check` fails if
either differs from what the generator produces.

## Regenerate

```sh
python -m pip install CairoSVG==2.8.2 mpmath
python docs/visuals/generate_banner.py --png --verify
python docs/visuals/generate_banner.py --check --png --verify
```

Byte comparison of the PNG assumes Cairo and DejaVu Sans, as for the other
figures. `--check` without `--png` checks the SVG alone.

## Provenance and rights

Drawn entirely by `docs/visuals/generate_banner.py` in this repository, with no
third-party image, logo or icon. It is distributed under the repository's
licence, the Mozilla Public License 2.0.

## Integration

| Destination | Placement |
| --- | --- |
| README | The image at the top, in place of `assets/social3.jpg`. |
| Wiki | The top of the Home page, delivered as a patch. |
| Webpage | `assets/banner.svg` is ready to use; `assets/social3.jpg` stays the social preview, because a 4:1 banner is cropped in link previews. |
