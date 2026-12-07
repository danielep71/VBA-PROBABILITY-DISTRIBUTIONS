#!/usr/bin/env python3
"""Render the parameter-effects small multiples (#247)."""
import argparse
from html import escape
import math
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parents[2]
SVG = ROOT / 'assets/parameter-effects.svg'
PNG = ROOT / 'assets/parameter-effects.png'
NAVY, BLUE, TEAL, INK, AMBER, GREY = '#0B2A5B', '#1F5AA6', '#096D72', '#2B3A4E', '#B45309', '#7A8798'
COLORS = (BLUE, TEAL, AMBER)
W, H = 1200, 1320
PW, PH, GAP, LEFT, TOP = 360, 330, 24, 36, 220
API = ('K_STATS_Normal_Density', 'K_STATS_StudentT_Density',
       'K_STATS_Gamma_Density', 'K_STATS_Poisson_PMF')


# Density / mass functions in binary64 (the model that is drawn).
def normal(x, mean, sd):
    return math.exp(-0.5*((x - mean)/sd)**2)/(sd*math.sqrt(2*math.pi))


def student(x, df):
    c = math.exp(math.lgamma((df + 1)/2) - math.lgamma(df/2))/math.sqrt(df*math.pi)
    return c*(1 + x*x/df)**(-(df + 1)/2)


def gamma(x, shape, scale):
    if x == 0:
        return 1/scale if shape == 1 else 0.0
    return math.exp((shape - 1)*math.log(x) - x/scale - math.lgamma(shape) - shape*math.log(scale))


def poisson(k, mean):
    return math.exp(-mean + k*math.log(mean) - math.lgamma(k + 1))


# Independent mpmath references (80 digits), plain textbook formulas.
def ref(kind, x, *p):
    import mpmath as mp
    x = mp.mpf(x)
    if kind == 'normal':
        return mp.exp(-((x - p[0])/p[1])**2/2)/(p[1]*mp.sqrt(2*mp.pi))
    if kind == 't':
        v = mp.mpf(p[0])
        return mp.gamma((v + 1)/2)/(mp.sqrt(v*mp.pi)*mp.gamma(v/2))*(1 + x*x/v)**(-(v + 1)/2)
    if kind == 'gamma':
        return x**(p[0] - 1)*mp.exp(-x/p[1])/(mp.gamma(p[0])*mp.mpf(p[1])**p[0])
    if kind == 'poisson':
        return mp.exp(-p[0])*mp.mpf(p[0])**int(x)/mp.factorial(int(x))


def frange(a, b, n):
    return [a + (b - a)*i/n for i in range(n + 1)]


# One panel = one varied parameter; everything else is fixed and stated.
PANELS = [
    dict(key='normal-mean', kind='normal', fn='normal', title='Normal · Mean', role='location',
         api='K_STATS_Normal_Density', fixed='StdDev = 1 fixed',
         values=(-2, 0, 2), label='Mean {}', args=lambda v: (v, 1), xr=(-6, 6), xt=(-6, -3, 0, 3, 6)),
    dict(key='normal-sd', kind='normal', fn='normal', title='Normal · StdDev', role='dispersion',
         api='K_STATS_Normal_Density', fixed='Mean = 0 fixed',
         values=(0.5, 1, 2), label='StdDev {}', args=lambda v: (0, v), xr=(-6, 6), xt=(-6, -3, 0, 3, 6)),
    dict(key='t-df', kind='t', fn='student', title='Student t · DegreesFreedom', role='tails',
         api='K_STATS_StudentT_Density', fixed='no Mean or StdDev',
         values=(1, 3, 30), label='DegreesFreedom {}', args=lambda v: (v,), xr=(-5, 5), xt=(-4, -2, 0, 2, 4)),
    dict(key='gamma-shape', kind='gamma', fn='gamma', title='Gamma · Shape', role='shape',
         api='K_STATS_Gamma_Density', fixed='ScaleParam = 1 fixed',
         values=(1, 2, 5), label='Shape {}', args=lambda v: (v, 1), xr=(0, 12), xt=(0, 3, 6, 9, 12)),
    dict(key='gamma-scale', kind='gamma', fn='gamma', title='Gamma · ScaleParam', role='scale',
         api='K_STATS_Gamma_Density', fixed='Shape = 2 fixed',
         values=(0.5, 1, 2), label='ScaleParam {}', args=lambda v: (2, v), xr=(0, 12), xt=(0, 3, 6, 9, 12)),
    dict(key='poisson-mean', kind='poisson', fn='poisson', title='Poisson · Mean', role='location, spread',
         api='K_STATS_Poisson_PMF', fixed='k on the x axis',
         values=(1, 4, 10), label='Mean {}', args=lambda v: (v,), xr=(0, 20), xt=(0, 5, 10, 15, 20)),
]
FN = {'normal': normal, 'student': student, 'gamma': gamma, 'poisson': poisson}
REF_ARGS = {'normal': lambda a: a, 't': lambda a: a, 'gamma': lambda a: a, 'poisson': lambda a: a}


def xs(panel):
    a, b = panel['xr']
    if panel['kind'] == 'poisson':
        return list(range(a, b + 1))
    return [x for x in frange(a, b, 240)]


def curve(panel, v):
    f = FN[panel['fn']]
    a = panel['args'](v)
    return [(x, f(x, *a)) for x in xs(panel)]


def ymax(panel):
    top = max(y for v in panel['values'] for _, y in curve(panel, v))
    for step in (0.05, 0.1, 0.2, 0.25, 0.5):
        for n in (4, 5):
            if step*n >= top*1.03:
                return step*n, step
    raise ValueError('No axis step fits')


def validate_api():
    text = (ROOT / 'docs/PUBLIC_API.txt').read_text(encoding='utf-8')
    sigs = dict(re.findall(r'\t(K_STATS_\w+)\t(.*)', text))
    for name in API:
        if name not in sigs:
            raise ValueError(f'Missing public function: {name}')
    for p in PANELS:
        param = p['title'].split('· ')[1]
        if param not in sigs[p['api']]:
            raise ValueError(f"{p['api']} has no parameter {param}")
    if 'ByVal Lambda' not in sigs.get('K_STATS_Exponential_Density', ''):
        raise ValueError('Exponential Lambda note needs revisiting')


def verify_reference():
    import mpmath as mp
    count = 0
    with mp.workdps(80):
        for p in PANELS:
            for v in p['values']:
                a = p['args'](v)
                for x, y in curve(p, v):
                    if p['kind'] == 'gamma' and x == 0:
                        continue
                    r = ref(p['kind'], x, *a)
                    if abs(mp.mpf(y) - r) > mp.mpf('1e-12')*r + mp.mpf('1e-300'):
                        raise ValueError(f"{p['key']} {v} x={x}: {y} vs {mp.nstr(r, 17)}")
                    count += 1
        # Each plotted density integrates to 1 over its full support; PMFs sum to 1.
        for p in PANELS:
            for v in p['values']:
                a = p['args'](v)
                if p['kind'] == 'poisson':
                    total = mp.fsum(ref('poisson', k, *a) for k in range(0, 200))
                else:
                    lo, hi = (0, mp.inf) if p['kind'] == 'gamma' else (-mp.inf, mp.inf)
                    total = mp.quad(lambda t: ref(p['kind'], t, *a), [lo, 1, hi] if p['kind'] == 'gamma' else [-mp.inf, 0, mp.inf])
                if abs(total - 1) > mp.mpf('1e-15'):
                    raise ValueError(f"{p['key']} {v}: total probability {total}")
        # Numbers quoted in the reading table.
        facts = [normal(0, 0, 0.5), normal(0, 0, 1), normal(0, 0, 2)]
        if [round(f, 3) for f in facts] != [0.798, 0.399, 0.199]:
            raise ValueError('Normal peak heights quoted in the table are wrong')
        if not (abs(student(0, 1) - 1/math.pi) < 1e-15 and student(4, 1) > student(4, 30)*10):
            raise ValueError('Student t tail statement is wrong')
        if not abs(gamma(1.0, 1, 1) - math.exp(-1)) < 1e-15:
            raise ValueError('Gamma Shape 1 is not the Exponential with rate 1')
    print(f'PASS: {count} plotted points, 18 curves, total probability 1; mpmath 80 digits')


def build_svg():
    out = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}" role="img" aria-labelledby="title desc">',
           '<title id="title">How parameters change a distribution</title>',
           '<desc id="desc">Six small multiples, one parameter varied at a time, three values each. Normal Mean shifts the curve; Normal StdDev widens it and lowers the peak; Student t DegreesFreedom thins the tails as it grows and approaches the Normal; Gamma Shape moves the curve from a decreasing exponential shape to a nearly symmetric hump; Gamma ScaleParam stretches the horizontal axis without changing the shape; Poisson Mean shifts and spreads the probability mass. Densities are heights, Poisson values are probabilities.</desc>',
           f'<rect width="{W}" height="{H}" fill="white"/>',
           '<g font-family="DejaVu Sans, Arial, sans-serif">']

    def text(x, y, s, size=18, color=INK, bold=False, anchor='start'):
        out.append(f'<text x="{x}" y="{y}" font-size="{size}" fill="{color}" font-weight="{"bold" if bold else "normal"}" text-anchor="{anchor}">{escape(s)}</text>')

    def rect(x, y, w, h, fill):
        out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="9" fill="{fill}"/>')

    def line(x1, y1, x2, y2, color=INK, dash=False, width=1.5):
        out.append(f'<path d="M{x1:.3f},{y1:.3f} L{x2:.3f},{y2:.3f}" fill="none" stroke="{color}" stroke-width="{width}"'+(' stroke-dasharray="5 4"' if dash else '')+'/>')

    text(36, 40, 'VBA PROBABILITY DISTRIBUTIONS', 17, BLUE, True)
    text(36, 91, 'How parameters change a distribution', 38, NAVY, True)
    text(36, 131, 'One parameter varied at a time    •    three values per panel    •    all others fixed', 23)
    rect(36, 154, 1128, 44, '#EAF1FA')
    text(54, 183, 'Python binary64 curves checked against an 80-digit reference. API parameter names. Not a VBA or Excel run.', 17, NAVY)

    for i, p in enumerate(PANELS):
        px = LEFT + (i % 3)*(PW + GAP)
        py = TOP + (i//3)*(PH + GAP)
        rect(px, py, PW, PH, '#F0F5FB')
        text(px+16, py+30, p['title'], 18, NAVY, True)
        text(px+16, py+52, p['api'], 13, INK)
        text(px+16, py+71, p['fixed'] + '  •  varies: ' + p['role'], 13, INK)
        # Legend.
        pname = p['title'].split('· ')[1]
        text(px+16, py+93, pname + ':', 13, INK)
        lx = px + 16 + 7.6*len(pname) + 24
        for c, v in zip(COLORS, p['values']):
            lab = f'{v:g}'
            line(lx, py+89, lx+16, py+89, c, width=3)
            text(lx+21, py+94, lab, 13, c, True)
            lx += 21 + 8.3*len(lab) + 16
        x0, y0, w, h = px+48, py+126, PW-48-16, 154
        a, b = p['xr']
        if p['kind'] == 'poisson':
            a, b = a - 0.7, b + 0.7
        top, step = ymax(p)

        def X(x):
            return x0 + (x - a)/(b - a)*w

        def Y(y):
            return y0 + h - y/top*h
        t = 0.0
        while t <= top + 1e-9:
            line(x0, Y(t), x0+w, Y(t), '#D5DFED')
            text(x0-8, Y(t)+5, f'{t:g}', 13, anchor='end')
            t += step
        for xt in p['xt']:
            line(X(xt), y0+h, X(xt), y0+h+5)
            text(X(xt), y0+h+22, f'{xt}', 13, anchor='middle')
        line(x0, y0+h, x0+w, y0+h)
        line(x0, y0, x0, y0+h)
        if p['kind'] == 'poisson':
            bw = w/(b - a)/3.4
            for j, (c, v) in enumerate(zip(COLORS, p['values'])):
                for k, y in curve(p, v):
                    cx = X(k) + (j - 1)*bw*1.05
                    out.append(f'<rect x="{cx-bw/2:.3f}" y="{Y(y):.3f}" width="{bw:.3f}" height="{y0+h-Y(y):.3f}" fill="{c}"/>')
            ylab, xlab = 'probability P(X = k)', 'k (number of events)'
        else:
            for c, v in zip(COLORS, p['values']):
                d = 'M' + ' L'.join(f'{X(x):.3f},{Y(y):.3f}' for x, y in curve(p, v))
                out.append(f'<path d="{d}" fill="none" stroke="{c}" stroke-width="2.5"/>')
            if p['kind'] == 't':
                d = 'M' + ' L'.join(f'{X(x):.3f},{Y(normal(x, 0, 1)):.3f}' for x, _ in curve(p, 1))
                out.append(f'<path d="{d}" fill="none" stroke="{GREY}" stroke-width="1.5" stroke-dasharray="5 4"/>')
                text(x0+w-4, y0+14, 'dashed: Normal(0, 1), reference', 12, GREY, anchor='end')
            ylab, xlab = 'density f(x)', 'x'
        text(x0, y0-8, ylab, 13)
        text(x0+w, y0+h+42, xlab, 13, anchor='end')

    # Reading table.
    ty = TOP + 2*PH + GAP + 24
    rect(36, ty, 1128, 272, '#F0F5FB')
    text(54, ty+30, 'What each parameter changes', 22, NAVY, True)
    cols = (54, 310, 540)
    for c, h_ in zip(cols, ('Parameter', 'Effect', 'Reading')):
        text(c, ty+62, h_, 16, NAVY, True)
    rows = [
        ('Normal Mean', 'location', 'Shifts the curve along x; shape and peak height (0.399) are unchanged.'),
        ('Normal StdDev', 'dispersion', 'Peak height 0.798, 0.399, 0.199 for 0.5, 1, 2; the area stays 1.'),
        ('Student t DegreesFreedom', 'tails', 'Smaller values give heavier tails (1 is the Cauchy case); 30 is close to Normal.'),
        ('Gamma Shape', 'skewness', 'Skewness is 2/√Shape: strongly right-skewed at 1, nearly symmetric by 5.'),
        ('Gamma ScaleParam', 'scale', 'Stretches x; the mean is Shape × ScaleParam. It is a scale, not a rate.'),
        ('Poisson Mean', 'location, spread', 'Mean and variance both equal Mean; skewness 1/√Mean falls as Mean grows.'),
    ]
    for i, r in enumerate(rows):
        for c, v in zip(cols, r):
            text(c, ty+92+i*28, v, 15, INK, c == cols[0])
    text(54, ty+262, 'Not every family has every parameter: Student t has no Mean or StdDev, Poisson has no scale.', 15, NAVY)

    by = ty + 272 + 20
    rect(36, by, 1128, 74, NAVY)
    text(54, by+30, 'DENSITY HEIGHT IS NOT PROBABILITY', 20, 'white', True)
    text(54, by+58, 'Continuous panels show density; only areas are probabilities. Poisson bars are probabilities.', 16, 'white')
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
            raise SystemExit('Parameter-effects SVG is stale')
    else:
        SVG.write_text(svg, encoding='utf-8')
    if args.png:
        import cairosvg
        rendered = cairosvg.svg2png(bytestring=svg.encode(), output_width=2*W, output_height=2*H)
        if args.check:
            if PNG.read_bytes() != rendered:
                raise SystemExit('Parameter-effects PNG is stale')
        else:
            PNG.write_bytes(rendered)
    print('PASS: public API mapping and parameter-effects visual')


if __name__ == '__main__':
    main()
