#!/usr/bin/env python3
"""Render the project banner (#251): the project name, a subtitle and the
standard Normal density with its lower 5% tail shaded, the tail that risk
measures read.

The curve is computed, not drawn by hand: every point is the standard Normal
density. --verify checks the counts in the subtitle against
docs/PUBLIC_API.txt, recomputes the tail with mpmath and checks the contrast
of every text colour against the background.

    python docs/visuals/generate_banner.py --png --verify
    python docs/visuals/generate_banner.py --check --png --verify
"""
import argparse
from html import escape
import math
from pathlib import Path

from generate_wiki_diagrams import NAVY, read

ROOT = Path(__file__).resolve().parents[2]
SVG = ROOT / 'assets/banner.svg'
PNG = ROOT / 'assets/banner.png'
W, H = 1600, 400
DEEP = '#061A3A'                       # lower stop of the background
WHITE, PALE, SKY, GOLD, GRID = '#FFFFFF', '#D6E4F5', '#8EC5FF', '#F5B942', '#5E7FA8'
FUNCTIONS, DISTRIBUTIONS = 112, 17
Z, TAIL = '-1.6449', '0.0500'          # P(Z < -1.6449), rounded to 4 decimals
ZTEXT = Z.replace('-', '−')
TITLE = 'VBA Probability Distributions'
SUBTITLE = 'Densities, distribution functions, direct tails and inverses'
COUNTS = f'{DISTRIBUTIONS} distributions  •  {FUNCTIONS} worksheet functions  •  native Excel VBA'
ALT = (f'{TITLE}: {SUBTITLE.lower()} for {DISTRIBUTIONS} distributions, {FUNCTIONS} worksheet functions, '
       f'native Excel VBA. The standard Normal density, with the lower 5% tail below z = {ZTEXT} shaded.')
# Text colours drawn on the background; each must reach WCAG AA (4.5:1).
TEXT_COLOURS = {'title': WHITE, 'subtitle': PALE, 'label': SKY, 'tail': GOLD, 'axis': PALE}

# Plot area: z from -4 to 4 on [X0, X1]; density 0 at BASE, the peak at TOP.
X0, X1, BASE, TOP = 990, 1530, 326, 86


def density(z):
    return math.exp(-z * z / 2) / math.sqrt(2 * math.pi)


def px(z):
    return X0 + (z + 4) / 8 * (X1 - X0)


def py(f):
    return BASE - f / density(0) * (BASE - TOP)


def path(z_from, z_to, closed):
    n = max(2, round((z_to - z_from) * 50))
    pts = [(px(z_from + (z_to - z_from) * i / n), py(density(z_from + (z_to - z_from) * i / n))) for i in range(n + 1)]
    d = 'M' + ' L'.join(f'{x:.2f},{y:.2f}' for x, y in pts)
    if closed:
        d += f' L{px(z_to):.2f},{BASE} L{px(z_from):.2f},{BASE} Z'
    return d


def luminance(hex_colour):
    def channel(c):
        c /= 255
        return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hex_colour[i:i + 2], 16) for i in (1, 3, 5))
    return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b)


def contrast(a, b):
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def verify():
    """Check the counts, the tail, the README alt text and the contrast."""
    names = [l.split('\t')[2] for l in read('docs/PUBLIC_API.txt').splitlines()
             if len(l.split('\t')) >= 4 and l.split('\t')[2].startswith('K_STATS_')]
    families = {n.split('_')[2] for n in names}
    if (len(names), len(families)) != (FUNCTIONS, DISTRIBUTIONS):
        raise ValueError(f'API has {len(names)} functions and {len(families)} families')
    import mpmath
    mpmath.mp.dps = 40
    z = mpmath.sqrt(2) * mpmath.erfinv(2 * mpmath.mpf('0.05') - 1)
    if mpmath.nstr(z, 5) != Z:
        raise ValueError(f'Lower 5% point is {z}, not {Z}')
    tail = mpmath.ncdf(mpmath.mpf(Z))
    if f'{float(tail):.4f}' != TAIL:
        raise ValueError(f'P(Z < {Z}) is {tail}, not {TAIL}')
    if f'alt="{ALT}"' not in (ROOT / 'README.md').read_text(encoding='utf-8'):
        raise ValueError('README alt text differs from the banner description')
    for name, colour in TEXT_COLOURS.items():
        for back in (NAVY, DEEP):
            ratio = contrast(colour, back)
            if ratio < 4.5:
                raise ValueError(f'{name} {colour} on {back}: contrast {ratio:.2f} < 4.5')


def build_svg():
    o = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}" role="img" aria-labelledby="title desc">',
         f'<title id="title">{escape(TITLE)}</title>', f'<desc id="desc">{escape(ALT)}</desc>',
         '<defs><linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">'
         f'<stop offset="0" stop-color="{NAVY}"/><stop offset="1" stop-color="{DEEP}"/></linearGradient></defs>',
         f'<rect width="{W}" height="{H}" fill="url(#bg)"/>',
         '<g font-family="DejaVu Sans, Arial, sans-serif">']

    def text(x, y, s, size, colour, bold=False, anchor='start', mono=False):
        family = ' font-family="DejaVu Sans Mono, Consolas, monospace"' if mono else ''
        o.append(f'<text x="{x}" y="{y}" font-size="{size}" fill="{colour}" font-weight="{"bold" if bold else "normal"}"'
                 f' text-anchor="{anchor}"{family}>{escape(s)}</text>')

    # Left: name and subtitle.
    o.append(f'<rect x="72" y="96" width="8" height="208" rx="3" fill="{SKY}"/>')
    text(104, 128, 'OPEN-SOURCE NUMERICAL LIBRARY FOR EXCEL', 18, SKY, True)
    text(104, 192, TITLE, 48, WHITE, True)
    text(104, 248, SUBTITLE, 25, PALE)
    text(104, 290, COUNTS, 20, PALE)
    # Right: the standard Normal density, lower 5% tail shaded.
    for k in range(-3, 4):
        o.append(f'<path d="M{px(k):.2f},{TOP - 6} L{px(k):.2f},{BASE}" stroke="{GRID}" stroke-width="1" stroke-dasharray="3 5" opacity="0.6"/>')
        text(f'{px(k):.2f}', BASE + 30, '0' if k == 0 else f'{k:+d}'.replace('-', '−'), 16, PALE, anchor='middle')
    o.append(f'<path d="{path(-4, 4, True)}" fill="{SKY}" opacity="0.16"/>')
    o.append(f'<path d="{path(-4, float(Z), True)}" fill="{GOLD}" opacity="0.85"/>')
    o.append(f'<path d="M{X0},{BASE} L{X1},{BASE}" stroke="{PALE}" stroke-width="1.5"/>')
    o.append(f'<path d="{path(-4, 4, False)}" fill="none" stroke="{SKY}" stroke-width="4" stroke-linejoin="round"/>')
    zx = px(float(Z))
    o.append(f'<path d="M{zx:.2f},{py(density(float(Z))) - 4:.2f} L{zx:.2f},{BASE}" stroke="{GOLD}" stroke-width="2"/>')
    text(X0, 158, f'P(Z < {ZTEXT})', 18, GOLD, True)
    text(X0, 182, f'= {TAIL}', 18, GOLD, True)
    text(X0, 206, 'lower 5% tail', 16, GOLD)
    text(X1, 380, 'Standard Normal density, computed', 15, PALE, anchor='end')
    return '\n'.join(o + ['</g>', '</svg>', ''])


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--check', action='store_true', help='fail if the committed files are stale')
    parser.add_argument('--png', action='store_true', help='also render the PNG (needs cairosvg)')
    parser.add_argument('--verify', action='store_true', help='check counts, tail and contrast (needs mpmath)')
    args = parser.parse_args()
    if args.verify:
        verify()
    svg = build_svg()
    if args.check:
        if SVG.read_text(encoding='utf-8') != svg:
            raise SystemExit('banner.svg is stale')
    else:
        SVG.write_text(svg, encoding='utf-8')
    if args.png:
        import cairosvg
        data = cairosvg.svg2png(bytestring=svg.encode(), output_width=2 * W, output_height=2 * H)
        if args.check:
            if PNG.read_bytes() != data:
                raise SystemExit('banner.png is stale')
        else:
            PNG.write_bytes(data)
    print('PASS: banner' + (' (facts verified)' if args.verify else ''))


if __name__ == '__main__':
    main()
