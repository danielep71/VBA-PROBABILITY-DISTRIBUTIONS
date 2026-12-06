#!/usr/bin/env python3
"""Render the 1 - CDF versus direct-survival tail illustration (#248)."""
import argparse
from html import escape
import math
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parents[2]
SVG = ROOT / 'assets/tail-aware.svg'
PNG = ROOT / 'assets/tail-aware.png'
NAVY, BLUE, TEAL, INK, AMBER = '#0B2A5B', '#1F5AA6', '#096D72', '#2B3A4E', '#B45309'
FLOOR = 1e-17
SQRT2 = math.sqrt(2)
TABLE_X = (6, 8, 10, 40)
POISSON = (200, 1)  # NumberEvents, Mean
API = ('K_STATS_NormalStandard_Cumulative', 'K_STATS_NormalStandard_Survival',
       'K_STATS_Poisson_LogPMF')


def cdf(x):
    return math.erfc(-x/SQRT2)/2


def direct(x):
    return math.erfc(x/SQRT2)/2


def one_minus_cdf(x):
    return 1.0 - cdf(x)


def grid():
    return [i/10 for i in range(0, 401)]


def poisson_pmf(k, mean):
    try:
        return math.exp(-mean)*mean**k/math.factorial(k)
    except OverflowError:
        return 0.0


def poisson_logpmf(k, mean):
    return -mean + k*math.log(mean) - math.lgamma(k + 1)


def validate_api():
    text = (ROOT / 'docs/PUBLIC_API.txt').read_text(encoding='utf-8')
    names = set(re.findall(r'\t(K_STATS_\w+)\t', text))
    for name in API:
        if name not in names:
            raise ValueError(f'Missing public function: {name}')
    # Log-space scope: no log-survival is claimed, so none may be assumed.
    if any(n.endswith(('Survival_Log', 'LogSurvival')) for n in names):
        raise ValueError('A log-survival function now exists; revisit the figure text')


def reference(x):
    import mpmath as mp
    return mp.erfc(mp.mpf(x)/mp.sqrt(2))/2


def relerr(value, ref):
    import mpmath as mp
    return float(abs(mp.mpf(value) - ref)/ref)


def verify_reference():
    """Independent 80-digit reference; the Python binary64 route is the model."""
    import mpmath as mp
    with mp.workdps(80):
        for x in grid():
            ref = reference(x)
            if ref == 0:
                raise ValueError('Reference underflowed in mpmath')
        worst = max(relerr(direct(x), reference(x)) for x in grid() if x <= 37)
        if worst > 2e-13:
            raise ValueError(f'Direct survival exceeds 2e-13 for z <= 37: {worst:.3g}')
        if not (relerr(direct(38), reference(38)) > 1e-9 and direct(38.4) > 0 and direct(38.5) == 0.0):
            raise ValueError('Subnormal-range annotation (z = 38 to 38.5) is wrong')
        for x in TABLE_X:
            ref = reference(x)
            if x < 37 and relerr(direct(x), ref) > 3e-14:
                raise ValueError(f'Direct survival lost accuracy at {x}')
        k, mean = POISSON
        ref = -mean + k*mp.log(mean) - mp.loggamma(k + 1)
        if abs(mp.mpf(poisson_logpmf(k, mean)) - ref) > mp.mpf('1e-10'):
            raise ValueError('Poisson LogPMF reference mismatch')
        true_pmf = mp.exp(ref)
        if not (true_pmf > 0 and poisson_pmf(k, mean) == 0.0 and true_pmf < mp.mpf('4.9e-324')):
            raise ValueError('Poisson PMF underflow annotation is wrong')
        if not (reference(40) < mp.mpf('4.9e-324') and direct(40) == 0.0):
            raise ValueError('Normal underflow annotation at z=40 is wrong')
        if not (one_minus_cdf(8.3) == 0.0 and reference(8.3) > 0):
            raise ValueError('1 - CDF rounding-to-zero annotation is wrong')
    print('PASS: 401 grid points, 4 table rows, Poisson LogPMF/underflow; mpmath 80 digits')


def sci(v):
    if v == 0:
        return '0'
    m, e = f'{v:.3e}'.split('e')
    return f'{m}e{int(e)}'


def build_svg():
    import mpmath as mp
    out = ['<svg xmlns="http://www.w3.org/2000/svg" width="1200" height="1130" viewBox="0 0 1200 1130" role="img" aria-labelledby="title desc">',
           '<title id="title">Why tail-aware functions matter: 1 − CDF versus direct survival</title>',
           '<desc id="desc">Standard Normal upper tail in binary64 against an 80-digit reference. The relative error of 1 − F(z) grows with z to total loss at z=8.3 where it rounds to zero, while direct survival stays below 2e-13 up to z=37, loses digits in the subnormal range from about z=37.5 and is zero from z=38.5. At z=40 both are zero because the true value 3.66e-350 is below the smallest positive Double. A Poisson example shows the log-probability being representable when the probability underflows.</desc>',
           '<rect width="1200" height="1130" fill="white"/>',
           '<g font-family="DejaVu Sans, Arial, sans-serif">']

    def text(x, y, s, size=18, color=INK, bold=False, anchor='start'):
        out.append(f'<text x="{x}" y="{y}" font-size="{size}" fill="{color}" font-weight="{"bold" if bold else "normal"}" text-anchor="{anchor}">{escape(s)}</text>')

    def rect(x, y, w, h, fill):
        out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="9" fill="{fill}"/>')

    def line(x1, y1, x2, y2, color=INK, dash=False):
        out.append(f'<path d="M{x1:.3f},{y1:.3f} L{x2:.3f},{y2:.3f}" fill="none" stroke="{color}" stroke-width="1.5"'+(' stroke-dasharray="5 4"' if dash else '')+'/>')

    text(36, 40, 'VBA PROBABILITY DISTRIBUTIONS', 17, BLUE, True)
    text(36, 91, 'Why tail-aware functions matter', 38, NAVY, True)
    text(36, 131, 'Z ~ Normal(0, 1)    •    upper tail S(z) = P(Z > z)    •    1 − F(z) versus direct Survival', 23)
    rect(36, 154, 1128, 44, '#EAF1FA')
    text(54, 183, 'Python binary64 illustration against an 80-digit reference. Not a VBA or Excel run, and not certified accuracy.', 18, NAVY)

    # Panel A: relative error curves, log scale.
    rect(36, 220, 1128, 470, '#F0F5FB')
    text(54, 252, 'Relative error of the upper tail, by threshold z', 22, NAVY, True)
    x0, y0, w, h = 130, 296, 980, 306
    lmin, lmax = math.log10(FLOOR), 0.0

    def point(x, err):
        err = max(err, FLOOR)
        return x0 + x/40*w, y0 + h - (math.log10(err) - lmin)/(lmax - lmin)*h

    for e in (-16, -12, -8, -4, 0):
        px, py = point(0, 10.0**e)
        line(x0, py, x0+w, py, '#D5DFED')
        text(x0-12, py+5, f'1e{e}' if e else '1', 15, anchor='end')
    for z in (0, 8, 16, 24, 32, 40):
        px, py = point(z, FLOOR)
        line(px, py, px, py+5)
        text(px, py+23, f'{z}', 15, anchor='middle')
    line(x0, y0+h, x0+w, y0+h)
    line(x0, y0, x0, y0+h)
    text(x0, y0-14, 'relative error (1 = all digits lost; floored at 1e-17 for exact results)', 17)
    text(x0+w, y0+h+43, 'threshold z', 16, anchor='end')
    series = []
    with mp.workdps(80):
        for x in grid():
            ref = reference(x)
            series.append((x, relerr(one_minus_cdf(x), ref), relerr(direct(x), ref)))
    for idx, color in ((1, AMBER), (2, BLUE)):
        d = 'M' + ' L'.join('{:.3f},{:.3f}'.format(*point(s[0], min(s[idx], 1.0))) for s in series)
        out.append(f'<path d="{d}" fill="none" stroke="{color}" stroke-width="2.5"/>')
    text(x0+330, y0+70, '1 − F(z): rounds to zero near z = 8.3', 17, AMBER, True)
    text(x0+330, y0+170, 'direct Survival: below 2e-13 up to z = 37', 17, BLUE, True)
    px, py = point(8.3, 1.0)
    out.append(f'<circle cx="{px:.3f}" cy="{py:.3f}" r="5" fill="{AMBER}"/>')
    text(px+10, py+20, 'z = 8.3', 16, AMBER, True)
    ux, uy = point(40, 1.0)
    out.append(f'<circle cx="{ux:.3f}" cy="{uy:.3f}" r="5" fill="{BLUE}"/>')
    text(point(37.2, 1.0)[0], uy+22, 'z = 40: true underflow', 16, BLUE, True, 'end')
    text(54, 665, 'The amber curve is cancellation: F(z) is rounded to a Double close to 1 before it is subtracted from 1.', 16)
    text(54, 685, 'Beyond z = 37 the blue curve loses digits as S(z) enters the subnormal range, then reaches 1 where it leaves the Double range.', 16)

    # Panel B: table.
    rect(36, 712, 1128, 232, '#F0F5FB')
    text(54, 744, 'Worked values (reference: 80-digit erfc)', 22, NAVY, True)
    cols = (54, 150, 420, 690, 920)
    for c, h_ in zip(cols, ('z', 'S(z) reference', '1 − F(z)  (rel. error)', 'direct S(z)  (rel. error)', 'reading')):
        text(c, 776, h_, 16, NAVY, True)
    with mp.workdps(80):
        rows = []
        for z in TABLE_X:
            ref = reference(z)
            a, b = one_minus_cdf(z), direct(z)
            kind = {6: 'cancellation', 8: 'cancellation', 10: 'rounds to 0', 40: 'true underflow'}[z]
            ea = 'n/a' if z == 40 else f'{relerr(a, ref):.2g}'
            eb = f'{relerr(b, ref):.2g}'
            rows.append((z, sci(float(ref)) if z < 40 else '3.66e-350', f'{sci(a)}  ({ea})', f'{sci(b)}  ({eb})', kind))
    for i, row in enumerate(rows):
        for c, v in zip(cols, row):
            text(c, 808+i*30, str(v), 16)
    text(54, 934, 'At z = 40 both are 0 because the true value is below the smallest positive Double (4.9e-324); the "1.0" error there is not a rounding defect.', 15)

    # Panel C: log space.
    rect(36, 966, 1128, 120, NAVY)
    k, mean = POISSON
    text(54, 998, 'LOG SPACE (DISCRETE ONLY IN THIS RELEASE)', 20, 'white', True)
    text(54, 1028, f'Poisson(mean {mean}) at k = {k}:  PMF = 4.66e-376 underflows to 0;  K_STATS_Poisson_LogPMF = {poisson_logpmf(k, mean):.4f}', 18, 'white')
    text(54, 1056, 'LogPMF functions exist for discrete families only; there is no log-survival. Direct tails also have finite-precision limits.', 17, 'white')
    text(36, 1112, 'Prefer K_STATS_NormalStandard_Survival over 1 − K_STATS_NormalStandard_Cumulative for small upper tails.', 18, NAVY)
    return '\n'.join(out+['</g>', '</svg>', ''])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--check', action='store_true')
    parser.add_argument('--png', action='store_true')
    parser.add_argument('--verify-reference', action='store_true', help='Verify using mpmath 1.3.0 at 80 digits')
    args = parser.parse_args()
    validate_api()
    if args.verify_reference:
        verify_reference()
    svg = build_svg()
    if args.check:
        if SVG.read_text(encoding='utf-8') != svg:
            raise SystemExit('Tail-aware SVG is stale')
    else:
        SVG.write_text(svg, encoding='utf-8')
    if args.png:
        import cairosvg
        rendered = cairosvg.svg2png(bytestring=svg.encode(), output_width=2400, output_height=2260)
        if args.check:
            if PNG.read_bytes() != rendered:
                raise SystemExit('Tail-aware PNG is stale')
        else:
            PNG.write_bytes(rendered)
    print('PASS: public API mapping and tail-aware visual')


if __name__ == '__main__':
    main()
