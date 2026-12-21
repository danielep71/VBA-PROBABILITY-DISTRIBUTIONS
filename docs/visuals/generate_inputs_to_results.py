#!/usr/bin/env python3
"""Render the "From inputs to results" workflow diagram (#249): choose a
distribution, supply its parameters, pick the function and the tail,
calculate, interpret the result and handle errors.

Every signature, default, failure message and number drawn is checked by
--verify against the repository (docs/PUBLIC_API.txt and the module source)
or recomputed with mpmath. The figure is an illustration, not an Excel run
and not certified accuracy.

    python docs/visuals/generate_inputs_to_results.py --png --verify
    python docs/visuals/generate_inputs_to_results.py --check --png --verify
"""
import argparse
from pathlib import Path
import re

from generate_wiki_diagrams import AMBER, BLUE, CARD, INK, NAVY, RED, SOFT, TEAL, Canvas, W, read

ROOT = Path(__file__).resolve().parents[2]
SVG = ROOT / 'assets/inputs-to-results.svg'
PNG = ROOT / 'assets/inputs-to-results.png'

# The worked example: the 95th percentile of a Gamma waiting time.
FUNCTION = 'K_STATS_Gamma_InverseCumulative'
P, SHAPE, SCALE = 0.95, 2, 1.5
RESULT = '7.1158'
ERRORS = (
    ('Probability = 1', 'Probability must be strictly between 0 and 1'),
    ('Shape = 0', 'Shape must be a finite strictly positive number within the parameter-magnitude guard (< 1E100)'),
)
# Question asked -> operation suffix, as the routing table shows it.
ROUTES = (
    ('Height of the density at x', 'Density', 'PMF for discrete families'),
    ('P(X ≤ x), the lower tail', 'Cumulative', ''),
    ('P(X > x), the upper tail', 'Survival', 'directly: not 1 − Cumulative'),
    ('x for a lower-tail probability p', 'InverseCumulative', ''),
    ('x for an upper-tail probability p', 'InverseSurvival', 'Standard Normal, Normal, Lognormal'),
)
INVERSE_SURVIVAL = {'NormalStandard', 'Normal', 'Lognormal'}


def api():
    rows = {}
    for line in read('docs/PUBLIC_API.txt').splitlines():
        p = line.split('\t')
        if len(p) >= 4 and p[2].startswith('K_STATS_'):
            rows[p[2]] = p[3]
    return rows


def verify():
    """Check every drawn fact against the repository and mpmath."""
    rows = api()
    signature = rows[FUNCTION]
    expected = (f'Public Function {FUNCTION}(ByVal Probability As Double, ByVal Shape As Double, '
                'ByVal ScaleParam As Double, Optional ByRef Status As String = "") As Variant')
    if signature != expected:
        raise ValueError(f'{FUNCTION} signature changed: {signature}')
    for op in ('Density', 'Cumulative', 'Survival', 'InverseCumulative'):
        if f'K_STATS_Gamma_{op}' not in rows:
            raise ValueError(f'Missing K_STATS_Gamma_{op}')
    if not any(n.endswith('_PMF') for n in rows):
        raise ValueError('No PMF function')
    inverse_survival = {n.split('_')[2] for n in rows if n.endswith('_InverseSurvival')}
    if inverse_survival != INVERSE_SURVIVAL:
        raise ValueError(f'Inverse-survival families changed: {inverse_survival}')
    defaults = {n.split('_')[2] for n, d in rows.items() if 'Optional ByVal' in d}
    if defaults != {'Normal'} or not all('Optional ByVal Mean As Double = 0#, Optional ByVal StdDev As Double = 1#' in d
                                         for n, d in rows.items() if 'Optional ByVal' in d):
        raise ValueError(f'Optional parameters changed: {defaults}')
    no_status = [n for n, d in rows.items() if 'Optional ByRef Status As String = ""' not in d]
    if no_status != ['K_STATS_NormalStandard_InverseCumulativeFast']:
        raise ValueError(f'Functions without Status changed: {no_status}')
    source = read('src/modules/M_STATS_PROBDIST_CONTINUOUS.bas')
    start = source.index(f'Public Function {FUNCTION}(')
    body = source[start:source.index('End Function', start)]
    messages = re.findall(r'FailMsg = "([^"]+)"', body)
    if [m for _, m in ERRORS] != messages[:2]:
        raise ValueError(f'Failure messages changed: {messages}')
    if 'PROB_SetStatus Status, vbNullString' not in body or 'CVErr(xlErrNum)' not in body:
        raise ValueError('Success or failure path changed')
    core = '\n'.join(l for l in read('src/modules/M_STATS_PROBDIST_CORE.bas').splitlines()
                     if l.strip() and not l.lstrip().startswith("'"))
    if not re.search(r'Public Sub PROB_SetStatus\([^)]*\)\s*\n\s*Status = Message\n', core):
        raise ValueError('PROB_SetStatus no longer stores the message unchanged')
    import mpmath
    mpmath.mp.dps = 40
    x = mpmath.findroot(lambda t: mpmath.gammainc(SHAPE, 0, t / SCALE, regularized=True) - P, 7)
    if mpmath.nstr(x, 5) != RESULT:
        raise ValueError(f'Quantile is {x}, not {RESULT}')
    back = mpmath.gammainc(SHAPE, 0, mpmath.mpf(RESULT) / SCALE, regularized=True)
    if abs(back - P) > 1e-6:
        raise ValueError(f'Round trip gives {back}')


def build_svg():
    c = Canvas(1510, 'From inputs to results',
               'Six steps from a question to a checked result, with one worked example: the 95th percentile of a Gamma '
               'waiting time with shape 2 and scale 1.5 is 7.1158. Choose the distribution, supply parameters in its '
               'convention and domain, select the function and the tail, calculate in a worksheet or in VBA, interpret '
               'the result, and handle #NUM! and #VALUE! with the Status message. Illustration, not an Excel run.')
    c.header('From inputs to results', 'Choose  •  parametrize  •  select  •  calculate  •  interpret  •  handle errors',
             'One worked example throughout: the 95th percentile of a Gamma waiting time. Values computed with mpmath.')
    x, w, y = 36, W - 72, 222
    steps = (
        ('1', 'CHOOSE THE DISTRIBUTION', BLUE, 120),
        ('2', 'SUPPLY THE PARAMETERS', BLUE, 150),
        ('3', 'SELECT THE FUNCTION AND THE TAIL', TEAL, 252),
        ('4', 'CALCULATE', NAVY, 150),
        ('5', 'INTERPRET THE RESULT', TEAL, 128),
        ('6', 'HANDLE ERRORS', RED, 236),
    )
    tops = []
    for number, title, color, h in steps:
        tops.append((y, h, color))
        c.rect(x, y, w, h, CARD)
        c.rect(x, y, 10, h, color, r=4)
        c.text(x + 30, y + 34, f'{number}  {title}', 21, color, True)
        y += h + 26
    for (top, h, _), (nxt, _, _) in zip(tops, tops[1:]):
        c.line(W / 2, top + h + 2, W / 2, nxt - 3, arrow=True)
    mono = 'font-family="DejaVu Sans Mono, Consolas, monospace"'

    def code(xx, yy, s, size=17, color=NAVY):
        from html import escape
        c.o.append(f'<text x="{xx}" y="{yy}" font-size="{size}" fill="{color}" {mono}>{escape(s)}</text>')

    left, right = x + 30, x + 600
    # 1
    t = tops[0][0]
    c.text(left, t + 66, 'Match what one observation measures to a family:', 17)
    c.text(left, t + 92, 'support, mechanism and tails. See the decision guide.', 17)
    c.text(right, t + 66, 'Example: a positive waiting time', 17, INK, True)
    c.text(right, t + 92, '→ Gamma (shape k, scale θ)', 18, BLUE, True)
    # 2
    t = tops[1][0]
    c.text(left, t + 66, 'Use the function’s convention and stay in its domain.', 17)
    c.text(left, t + 92, 'Only the Normal functions have defaults:', 17)
    c.text(left, t + 118, 'Mean = 0, StdDev = 1.', 17)
    c.text(right, t + 66, f'Shape = {SHAPE}, ScaleParam = {SCALE}', 18, BLUE, True)
    c.text(right, t + 92, f'a scale, not a rate: mean = {SHAPE} × {SCALE} = {SHAPE * SCALE:g}', 17)
    c.text(right, t + 118, 'Domain: both finite and > 0; Shape < 1E100', 17)
    # 3
    t = tops[2][0]
    c.text(left, t + 64, 'QUESTION', 14, INK, True)
    c.text(left + 420, t + 64, 'K_STATS_<Family>_…', 14, INK, True)
    for i, (question, op, note) in enumerate(ROUTES):
        yy = t + 92 + i * 27
        c.text(left, yy, question, 17)
        code(left + 420, yy, op, 17, TEAL)
        if note:
            c.text(left + 640, yy, note, 15, AMBER if op == 'Survival' else INK)
    c.text(left, t + 236, f'Example: x with P(X ≤ x) = {P}  →  {FUNCTION}', 17, NAVY, True)
    # 4
    t = tops[3][0]
    c.text(left, t + 66, 'Worksheet: the cell shows the value or an error.', 17)
    code(left, t + 94, f'={FUNCTION}({P}, {SHAPE}, {SCALE})')
    c.text(left, t + 124, 'VBA: the last argument, Status, returns the reason.', 17)
    code(right - 20, t + 66, 'Dim X As Variant, S As String', 16)
    code(right - 20, t + 94, f'X = {FUNCTION}( _', 16)
    code(right + 20, t + 122, f'{P}, {SHAPE}#, {SCALE}#, S)', 16)
    # 5
    t = tops[4][0]
    c.text(left, t + 74, f'{RESULT}', 26, TEAL, True)
    c.text(left + 110, t + 74, f'P(X ≤ {RESULT}) = {P}: 95% of waiting times are at most {RESULT}.', 17)
    c.text(left, t + 106, f'On success Status is empty. Round trip: K_STATS_Gamma_Cumulative({RESULT}, {SHAPE}, {SCALE}) ≈ {P}.', 16)
    # 6
    t = tops[5][0]
    c.text(left, t + 64, 'The function returns an error value, never a guess. In VBA, test IsError and read Status:', 17)
    code(left, t + 92, 'If IsError(X) Then Debug.Print S', 16)
    for i, (case, message) in enumerate(ERRORS):
        yy = t + 128 + i * 34
        code(left, yy, f'{case}', 16, INK)
        code(left + 190, yy, '#NUM!', 16, RED)
        c.wrapped(left + 270, yy, f'Status: {message}', 78, 15)
    c.text(left, t + 214, '#NUM!: outside the domain or the supported range.  #VALUE!: an unexpected runtime failure.', 16)
    yb = tops[-1][0] + tops[-1][1] + 56
    c.rect(36, yb - 26, W - 72, 74, SOFT)
    c.text(54, yb, 'Install: INSTALLATION.md  •  Every function: docs/PUBLIC_API.txt, wiki API Reference', 16, NAVY)
    c.text(54, yb + 30, 'Errors: wiki Error Handling and Diagnostics, Troubleshooting  •  Companion: docs/visuals/inputs-to-results.md', 16, NAVY)
    return c.done()


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--check', action='store_true', help='fail if the committed files are stale')
    parser.add_argument('--png', action='store_true', help='also render the PNG (needs cairosvg)')
    parser.add_argument('--verify', action='store_true', help='check every drawn fact (needs mpmath)')
    args = parser.parse_args()
    if args.verify:
        verify()
    svg = build_svg()
    if args.check:
        if SVG.read_text(encoding='utf-8') != svg:
            raise SystemExit('inputs-to-results.svg is stale')
    else:
        SVG.write_text(svg, encoding='utf-8')
    if args.png:
        import cairosvg
        data = cairosvg.svg2png(bytestring=svg.encode(), output_width=2 * W, output_height=3020)
        if args.check:
            if PNG.read_bytes() != data:
                raise SystemExit('inputs-to-results.png is stale')
        else:
            PNG.write_bytes(data)
    print('PASS: inputs-to-results' + (' (facts verified)' if args.verify else ''))


if __name__ == '__main__':
    main()
