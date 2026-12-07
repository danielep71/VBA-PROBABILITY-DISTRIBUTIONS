#!/usr/bin/env python3
"""Render four explanatory diagrams: module map, call flow, accuracy tiers and
evidence pipeline. Every fact drawn is read from, or checked against, a file
in the repository."""
import argparse
import collections
import csv
from html import escape
import math
from pathlib import Path
import re
import textwrap

ROOT = Path(__file__).resolve().parents[2]
NAVY, BLUE, TEAL, INK, AMBER, RED = '#0B2A5B', '#1F5AA6', '#096D72', '#2B3A4E', '#B45309', '#B42318'
CARD, SOFT = '#F0F5FB', '#EAF1FA'
FIGURES = ('module-map', 'call-flow', 'accuracy-tiers', 'evidence-pipeline')
W = 1200
MODULES = ('CORE', 'SPECIALFUNCS', 'NORMALFAMILY', 'TFAMILY', 'CONTINUOUS', 'DISCRETE')
FAMILY_MODULES = ('NORMALFAMILY', 'TFAMILY', 'CONTINUOUS', 'DISCRETE')


def read(path):
    return (ROOT / path).read_text(encoding='latin-1')


# ----------------------------------------------------------------- facts ---
def module_facts():
    """Public K_STATS counts and families per module, and cross-module use."""
    api = collections.defaultdict(list)
    for line in read('docs/PUBLIC_API.txt').splitlines():
        p = line.split('\t')
        if len(p) >= 4 and p[2].startswith('K_STATS_'):
            api[p[0].split('M_STATS_PROBDIST_')[-1][:-4]].append(p[2])
    code, public = {}, {}
    for m in MODULES:
        text = read(f'src/modules/M_STATS_PROBDIST_{m}.bas')
        code[m] = '\n'.join(l for l in text.splitlines() if not l.lstrip().startswith("'"))
    for m, c in code.items():
        for r in (r'(?im)^\s*Public\s+(?:Function|Sub)\s+(\w+)', r'(?im)^\s*Public\s+(?:Const|Enum|Type)\s+(\w+)'):
            for name in re.findall(r, c):
                public[name] = m
    edges = collections.Counter()
    for m, c in code.items():
        for word in set(re.findall(r'\b\w+\b', c)):
            owner = public.get(word)
            if owner and owner != m:
                edges[(m, owner)] += 1
    return api, edges


def tier_rows():
    rows = list(csv.DictReader((ROOT / 'benchmark/accuracy_guarantees.csv').open(encoding='utf-8')))
    return rows


# ----------------------------------------------------------------- canvas ---
class Canvas:
    def __init__(self, height, title, desc):
        self.h = height
        self.o = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{height}" viewBox="0 0 {W} {height}" role="img" aria-labelledby="title desc">',
                  f'<title id="title">{escape(title)}</title>', f'<desc id="desc">{escape(desc)}</desc>',
                  '<defs><marker id="arr" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="8" markerHeight="8" orient="auto-start-reverse"><path d="M0,0 L10,5 L0,10 z" fill="#2B3A4E"/></marker></defs>',
                  f'<rect width="{W}" height="{height}" fill="white"/>', '<g font-family="DejaVu Sans, Arial, sans-serif">']

    def text(self, x, y, s, size=16, color=INK, bold=False, anchor='start'):
        self.o.append(f'<text x="{x}" y="{y}" font-size="{size}" fill="{color}" font-weight="{"bold" if bold else "normal"}" text-anchor="{anchor}">{escape(str(s))}</text>')

    def rect(self, x, y, w, h, fill, stroke=None, r=9):
        s = f' stroke="{stroke}" stroke-width="2"' if stroke else ''
        self.o.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{r}" fill="{fill}"{s}/>')

    def line(self, x1, y1, x2, y2, color=INK, width=1.5, dash=False, arrow=False):
        self.o.append(f'<path d="M{x1:.2f},{y1:.2f} L{x2:.2f},{y2:.2f}" fill="none" stroke="{color}" stroke-width="{width}"'
                      + (' stroke-dasharray="5 4"' if dash else '') + (' marker-end="url(#arr)"' if arrow else '') + '/>')

    def wrapped(self, x, y, s, width_chars, size=14, color=INK, bold=False, lead=None):
        lead = lead or size + 5
        lines = textwrap.wrap(s, width_chars)
        for i, l in enumerate(lines):
            self.text(x, y + i*lead, l, size, color, bold)
        return len(lines)

    def header(self, title, subtitle, note):
        self.text(36, 40, 'VBA PROBABILITY DISTRIBUTIONS', 17, BLUE, True)
        self.text(36, 91, title, 38, NAVY, True)
        self.text(36, 131, subtitle, 23)
        self.rect(36, 154, 1128, 44, SOFT)
        self.text(54, 183, note, 17, NAVY)

    def done(self):
        return '\n'.join(self.o + ['</g>', '</svg>', ''])


# ---------------------------------------------------------- figure 1: map ---
def fig_module_map():
    api, edges = module_facts()
    c = Canvas(940, 'How the source modules fit together',
               'Six production modules in three layers. CORE is the shared foundation, SPECIALFUNCS holds the special-function kernels, and four family modules hold the 112 public K_STATS functions. Every family module uses CORE and SPECIALFUNCS; no family module uses another family module. Import order is CORE, SPECIALFUNCS, then the families.')
    c.header('How the source modules fit together', 'Six production modules  •  three layers  •  dependencies read from the source',
             'Illustration of the repository layout. Dependency counts are read from src/modules; not a runtime trace.')
    c.rect(36, 220, 1128, 500, CARD)
    bw, gap, x0 = 255, 24, 54
    c.text(54, 252, 'LAYER 3 · DISTRIBUTION FAMILIES (worksheet-visible)', 15, NAVY, True)
    for i, m in enumerate(FAMILY_MODULES):
        x = x0 + i*(bw + gap)
        c.rect(x, 262, bw, 150, 'white', BLUE)
        c.text(x+14, 290, m, 18, NAVY, True)
        c.text(x+14, 314, f'{len(api[m])} public functions', 15, BLUE, True)
        fams = ', '.join(sorted({n.split('_')[2] for n in api[m]}))
        c.wrapped(x+14, 338, fams, 27, 14)
        c.text(x+14, 402, f'uses CORE {edges[(m, "CORE")]} · SPECIALFUNCS {edges[(m, "SPECIALFUNCS")]}', 13, INK)
        c.line(x + bw/2, 412, x + bw/2, 452, BLUE, 2, arrow=True)
    c.rect(54, 452, 1092, 80, 'white', TEAL)
    c.text(72, 482, 'LAYER 2 · SPECIALFUNCS', 18, NAVY, True)
    c.text(72, 508, 'log-gamma and log-beta, incomplete gamma and beta, and their inverses', 15)
    c.text(1128, 482, f'uses CORE {edges[("SPECIALFUNCS", "CORE")]} symbols', 14, INK, anchor='end')
    c.line(600, 532, 600, 584, TEAL, 2, arrow=True)
    c.rect(54, 584, 1092, 80, 'white', NAVY)
    c.text(72, 614, 'LAYER 1 · CORE', 18, NAVY, True)
    c.text(72, 640, 'constants, finite and magnitude checks, guarded arithmetic, Log1p and Expm1, diagnostics', 15)
    c.text(1128, 614, 'not a distribution family', 14, INK, anchor='end')
    c.text(54, 700, 'Each arrow means "calls Public members of". The counts are distinct Public members of the lower module that the upper module references.', 14)
    c.rect(36, 740, 1128, 140, CARD)
    c.text(54, 772, 'Import order', 22, NAVY, True)
    steps = (('1', 'CORE'), ('2', 'SPECIALFUNCS'), ('3', 'the four family modules, any order'))
    x = 54
    for i, (n, label) in enumerate(steps):
        w = 210 if i < 2 else 400
        c.rect(x, 790, w, 50, 'white', BLUE)
        c.text(x+14, 822, f'{n}  {label}', 16, NAVY, True)
        if i < 2:
            c.line(x+w, 815, x+w+34, 815, BLUE, 2, arrow=True)
        x += w + 34
    c.text(54, 868, 'No family module calls another family module. No class modules, forms or Windows API declarations.', 15, INK)
    c.text(36, 918, 'Public surface: 112 K_STATS_ functions across the four family modules (docs/PUBLIC_API.txt).', 16, NAVY)
    return c.done()


def verify_module_map():
    api, edges = module_facts()
    if sum(len(v) for k, v in api.items() if k in FAMILY_MODULES) != 112 or set(api) - set(FAMILY_MODULES):
        raise ValueError('Public K_STATS count or module list changed (112 expected, family modules only)')
    for a in FAMILY_MODULES:
        for b in FAMILY_MODULES:
            if a != b and edges[(a, b)]:
                raise ValueError(f'{a} now uses {b}; revisit the "no family uses another" statement')
        if not edges[(a, 'CORE')]:
            raise ValueError(f'{a} no longer uses CORE')
    if not edges[('SPECIALFUNCS', 'CORE')] or edges[('CORE', 'SPECIALFUNCS')]:
        raise ValueError('CORE/SPECIALFUNCS direction changed')
    inst = read('INSTALLATION.md')
    if not re.search(r'\| 1 \|[^|]*M_STATS_PROBDIST_CORE\.bas[^\n]*\n\| 2 \|[^|]*SPECIALFUNCS', inst):
        raise ValueError('Import order in INSTALLATION.md changed')
    if 'no class\nmodules, user forms or Windows API declarations' not in inst:
        raise ValueError('The no-class-modules statement in INSTALLATION.md changed')
    return f'module map: {sum(edges.values())} dependency references, 112 public functions'


# ---------------------------------------------------------- figure 2: flow ---
CALL_TOKENS = ('On Error GoTo Err_Handler', 'PROB_SetStatus Status, vbNullString', 'PROB_CN_ValidateXShapeScale',
               'PROB_DENSITY_SHAPE_MAX', 'PROB_TryGammaLogPdf', 'PROB_TryGammaDensityPair', 'PROB_PairRouteNeeded',
               'GoTo Fail_Num', 'CVErr(xlErrValue)', 'Err_Handler:')


def fig_call_flow():
    c = Canvas(1150, 'Anatomy of a public call',
               'Flowchart of K_STATS_Gamma_Density: clear Status, validate inputs, check the validated envelope, handle the support boundary, compute with guarded kernels, return a Double. Invalid inputs, an unsupported magnitude, a density pole and a failed kernel return #NUM!; at x = 0 the result is 1/ScaleParam for Shape = 1 and 0 for Shape above 1; any unexpected runtime error returns #VALUE!; a valid underflow returns zero. Every failure writes a readable message to the optional Status argument.')
    c.header('Anatomy of a public call', 'K_STATS_Gamma_Density as the worked example  •  one path in, a Double or a typed error out',
             'Read from the source of M_STATS_PROBDIST_CONTINUOUS (the Gamma density). Not an Excel run.')
    c.rect(36, 220, 1128, 864, CARD)
    c.text(54, 252, 'WHAT THE FUNCTION DOES', 15, NAVY, True)
    c.text(700, 252, 'WHAT THE CALLER GETS', 15, NAVY, True)
    steps = (
        ('1  Call', '=K_STATS_Gamma_Density(x, Shape, ScaleParam) or the same from VBA with a Status variable', None),
        ('2  Initialize', 'On Error GoTo Err_Handler; Status is cleared', None),
        ('3  Validate inputs', 'PROB_CN_ValidateXShapeScale: X, Shape and ScaleParam under their numerical contracts', ('#NUM!', 'invalid domain', AMBER)),
        ('4  Check the validated envelope', 'Shape above PROB_DENSITY_SHAPE_MAX is rejected, not answered inaccurately', ('#NUM!', 'outside the measured envelope', AMBER)),
        ('5  Handle the support boundary', 'below the support the density is 0; at x = 0 it depends on Shape', ('0, 1/ScaleParam or #NUM!', ('x < 0 gives 0; at x = 0 it depends on Shape:', '1/ScaleParam if Shape = 1, 0 if above 1, #NUM! if below'), TEAL)),
        ('6  Compute with guarded kernels', 'log-density via PROB_TryGammaLogPdf; pair route PROB_TryGammaDensityPair where needed', ('#NUM!', 'kernel failed or overflow', AMBER)),
        ('7  Return', 'a finite Double; valid exponential underflow is returned as 0', ('Double', 'a number, or 0 on valid underflow', TEAL)),
    )
    y, bh, gap = 266, 80, 20
    for i, (title, body, out) in enumerate(steps):
        c.rect(54, y, 600, bh, 'white', BLUE)
        c.text(72, y+28, title, 17, NAVY, True)
        c.wrapped(72, y+52, body, 70, 14)
        if i < len(steps) - 1:
            c.line(354, y+bh, 354, y+bh+gap, BLUE, 2, arrow=True)
        if out:
            label, sub, col = out
            c.line(654, y+bh/2, 700, y+bh/2, col, 2, arrow=True)
            if isinstance(sub, tuple):
                c.rect(700, y+4, 446, bh-8, 'white', col)
                c.text(716, y+28, label, 18, col, True)
                c.text(716, y+46, sub[0], 14)
                c.text(716, y+64, sub[1], 14)
            else:
                c.rect(700, y+10, 446, bh-20, 'white', col)
                c.text(716, y+36, label, 18, col, True)
                c.text(716, y+56, sub, 14)
        y += bh + gap
    hy = y + 6
    c.rect(54, hy, 600, 70, 'white', RED)
    c.text(72, hy+28, 'Err_Handler', 17, NAVY, True)
    c.text(72, hy+52, 'any unexpected runtime error in steps 2 to 7', 14)
    c.line(654, hy+35, 700, hy+35, RED, 2, arrow=True)
    c.rect(700, hy+10, 446, 50, 'white', RED)
    c.text(716, hy+32, '#VALUE!', 18, RED, True)
    c.text(716, hy+52, 'unexpected failure', 14)
    c.text(54, 1066, 'Every failure path writes a readable message to the optional Status argument; the worksheet sees only the error value.', 15, NAVY)
    c.text(36, 1122, 'Invalid input and non-convergence are #NUM!; only the unanticipated is #VALUE!. A valid underflow to 0 is a result, not an error.', 17, NAVY)
    return c.done()


def verify_call_flow():
    src = read('src/modules/M_STATS_PROBDIST_CONTINUOUS.bas')
    start = src.index('Public Function K_STATS_Gamma_Density(')
    body = src[start:src.index('End Function', start)]
    for t in CALL_TOKENS:
        if t not in body:
            raise ValueError(f'K_STATS_Gamma_Density no longer contains {t!r}')
    for phrase in ('below the support', 'returns #NUM! for Shape < 1, 1 / ScaleParam for Shape = 1, and zero for Shape > 1', 'Mathematically valid exponential underflow returns zero'):
        if phrase not in re.sub(r"\n'[ ]*", ' ', body):
            raise ValueError(f'Header text changed: {phrase!r}')
    if 'Optional ByRef Status As String' not in body:
        raise ValueError('Status parameter changed')
    return f'call flow: {len(CALL_TOKENS)} source tokens and 3 header statements found in K_STATS_Gamma_Density'


# ---------------------------------------------------------- figure 3: tiers ---
RULES = (('forward relative error', 'forward', '#1F5AA6', 'max(target, 1E-13)'),
         ('inverse', 'inverse', '#096D72', 'max(target, 1E-12)'),
         ('absolute or residual metric', 'absolute', '#B45309', 'guarantee = target'))


def rule_of(basis):
    for _, key, _, _ in RULES:
        if basis.startswith(key if key != 'absolute' else 'absolute'):
            return key
    return 'none'


def fig_tiers():
    rows = tier_rows()
    num = [r for r in rows if r['guarantee']]
    counts = collections.Counter(rule_of(r['basis']) for r in rows)
    raised = collections.Counter(rule_of(r['basis']) for r in num if float(r['guarantee']) > float(r['measured_target']))
    c = Canvas(1130, 'Measured target and guarantee',
               f'Scatter of {len(num)} accuracy contracts on log axes, measured target on the horizontal axis and guarantee on the vertical axis. Forward relative-error contracts are raised to a floor of 1E-13 and inverse contracts to 1E-12; absolute and residual contracts keep their target. No guarantee is ever stricter than its target. One contract has no numeric threshold.')
    c.header('Measured target and guarantee', f'{len(rows)} accuracy contracts  •  the guarantee is derived from the target by a fixed rule',
             'Read from benchmark/accuracy_guarantees.csv. A policy picture, not a measurement of any function.')
    c.rect(36, 220, 1128, 150, CARD)
    c.text(54, 252, 'The rule (fixed, never chosen by hand)', 22, NAVY, True)
    xs = (54, 470, 780)
    for (label, key, col, rule), x in zip(RULES, xs):
        c.rect(x, 270, 12, 12, col, r=2)
        c.text(x+20, 281, f'{label}: {counts[key]} contracts', 15, col, True)
        c.text(x+20, 303, rule, 15)
        if key != 'absolute':
            c.text(x+20, 325, f'{raised[key]} of {counts[key]} sit on the floor (target below it)', 14)
        else:
            c.text(x+20, 325, 'tolerances kept as measured', 14)
    c.text(54, 352, f'{counts["none"]} contract has no numeric threshold and therefore no guarantee.', 14)
    # Scatter.
    c.rect(36, 392, 1128, 640, CARD)
    c.text(54, 424, 'Each dot is one contract', 22, NAVY, True)
    x0, y0, w, h = 130, 470, 980, 440
    lo, hi = -17.0, -4.0

    def pos(t, g):
        lt = max(math.log10(t), lo) if t > 0 else lo
        lg = max(math.log10(g), lo) if g > 0 else lo
        return x0 + (lt - lo)/(hi - lo)*w, y0 + h - (lg - lo)/(hi - lo)*h
    for e in range(-16, -3, 2):
        px, py = pos(10.0**e, 10.0**e)
        c.line(x0, py, x0+w, py, '#D5DFED')
        c.text(x0-10, py+5, f'1e{e}', 14, anchor='end')
        c.text(px, y0+h+24, f'1e{e}', 14, anchor='middle')
    c.line(x0, y0+h, x0+w, y0+h)
    c.line(x0, y0, x0, y0+h)
    c.text(x0, y0-12, 'guarantee (gates the release)', 15)
    c.text(x0+w, y0+h+48, 'measured target (reported, never a release blocker on its own)', 15, anchor='end')
    a, b = pos(1e-17, 1e-17), pos(1e-4, 1e-4)
    c.line(a[0], a[1], b[0], b[1], INK, 1.5, dash=True)
    c.text(b[0]-10, b[1]+76, 'guarantee = target', 14, anchor='end')
    for fl, lab, col in ((1e-13, 'forward floor 1e-13', BLUE), (1e-12, 'inverse floor 1e-12', TEAL)):
        px, py = pos(1e-17, fl)
        c.line(x0, py, x0+w, py, col, 1.5, dash=True)
        c.text(x0+w-6, py-6, lab, 14, col, True, 'end')
    colors = {k: col for _, k, col, _ in RULES}
    for r in num:
        t, g = float(r['measured_target']), float(r['guarantee'])
        px, py = pos(t, g)
        c.o.append(f'<circle cx="{px:.2f}" cy="{py:.2f}" r="4" fill="{colors[rule_of(r["basis"])]}" fill-opacity="0.55"/>')
    zeros = sum(1 for r in num if float(r['measured_target']) == 0)
    c.text(x0+70, y0+h-8, f'{zeros} contract{"s" if zeros != 1 else ""} with target 0 sit{"" if zeros != 1 else "s"} on the left edge (log scale)', 13)
    c.text(54, 1004, 'Dots above the dashed diagonal were raised to a floor; dots on it keep their target. None lies below it.', 15, NAVY)
    c.text(36, 1076, 'The floors set the guaranteed accuracy; the measured targets show what the contracts demonstrate today.', 17, NAVY)
    return c.done()


def verify_tiers():
    rows = tier_rows()
    num = [r for r in rows if r['guarantee']]
    if any(float(r['guarantee']) < float(r['measured_target']) for r in num):
        raise ValueError('A guarantee is stricter than its target')
    for r in num:
        t, g, k = float(r['measured_target']), float(r['guarantee']), rule_of(r['basis'])
        want = {'forward': max(t, 1e-13), 'inverse': max(t, 1e-12), 'absolute': t}[k]
        if abs(g - want) > 1e-6*want:
            raise ValueError(f"{r['contract_id']}: guarantee {g} differs from the rule {want}")
    if len(rows) - len(num) != 1:
        raise ValueError('Number of contracts without a threshold changed')
    policy = read('benchmark/accuracy_tiers.py')
    for t in ('FORWARD_FLOOR = Decimal("1E-13")', 'INVERSE_FLOOR = Decimal("1E-12")'):
        if t not in policy:
            raise ValueError(f'accuracy_tiers.py no longer has {t}')
    return f'accuracy tiers: {len(rows)} contracts, every guarantee follows its rule and none is stricter than its target'


# ------------------------------------------------------- figure 4: pipeline ---
PIPE_TOKENS = {
    'docs/EXCEL_CERTIFICATION.md': ('excel-vba-regression.yml', 'apply_excel_export.py', 'the evidence commit is the direct child',
                                    'the runner never writes to the repository', 'Excel waves are batched',
                                    'Release certification of the exact tagged commit', 'Defect fix inside existing guarantees',
                                    'VBA change with identical code', 'Python, CI or documentation only', 'New numerical claim'),
    'docs/EXCEL_VBA_CI.md': ('isolated Excel COM instance', 'imports the exact candidate modules'),
}


def fig_pipeline():
    c = Canvas(1100, 'From a merged change to certified evidence',
               'Pipeline: changes merge into the release branch; the Excel VBA Regression workflow is dispatched on the candidate commit; the self-hosted runner executes the exact candidate modules in an isolated Excel and exports the grids; a person downloads the artifact, applies it with apply_excel_export.py, which refuses unless every binding holds, and commits the evidence as the direct child of the candidate; the Accuracy Gate then validates it. A table lists which kinds of change need a wave.')
    c.header('From a merged change to certified evidence', 'Excel waves are batched  •  the runner exports, a person commits the evidence',
             'Read from docs/EXCEL_CERTIFICATION.md and docs/EXCEL_VBA_CI.md. A process picture, not a run.')
    c.rect(36, 220, 1128, 470, CARD)
    cards = (
        ('1  Merge', 'Task pull requests land on release/*. One wave certifies every change merged since the last.'),
        ('2  Dispatch', 'Run the Excel VBA Regression workflow on the commit to export, selecting only the grids to claim.'),
        ('3  Runner', 'Isolated Excel instance; imports the exact candidate modules, runs every suite, exports the grids.'),
        ('4  Download', 'Fetch the export artifact into an empty directory. A failed run still uploads it, with the reason.'),
        ('5  Apply', 'apply_excel_export.py refuses, writing nothing, unless the export passed and every binding holds.'),
    )
    cw, gap = 200, 22
    for i, (t, b) in enumerate(cards):
        x = 54 + i*(cw + gap)
        c.rect(x, 262, cw, 190, 'white', BLUE)
        c.text(x+14, 292, t, 18, NAVY, True)
        c.wrapped(x+14, 318, b, 21, 14)
        if i < 4:
            c.line(x+cw, 357, x+cw+gap, 357, BLUE, 2, arrow=True)
    c.text(54, 252, 'THE WAVE, STEP BY STEP', 15, NAVY, True)
    c.rect(54, 500, 500, 130, 'white', TEAL)
    c.text(72, 530, '6  Evidence commit', 18, NAVY, True)
    c.wrapped(72, 556, 'A person commits it, as the direct child of the exported candidate. The runner never writes to the repository.', 52, 14)
    c.rect(646, 500, 500, 130, 'white', TEAL)
    c.text(664, 530, '7  Validate', 18, NAVY, True)
    c.wrapped(664, 556, 'The Accuracy Gate checks the committed records on every change. A later change to certified VBA invalidates them.', 52, 14)
    c.line(554, 575, 646, 575, TEAL, 2, arrow=True)
    c.line(1042, 452, 1042, 476, BLUE, 2)
    c.line(1042, 476, 304, 476, BLUE, 2)
    c.line(304, 476, 304, 500, BLUE, 2, arrow=True)
    c.rect(36, 710, 1128, 300, CARD)
    c.text(54, 742, 'Which changes need a wave', 22, NAVY, True)
    rows = (('New numerical claim', 'a preregistration with predictions, frozen before evaluation, and an untouched holdout'),
            ('Defect fix inside existing guarantees', 'a regression test, and the main-grid export of the batch wave that certifies it'),
            ('VBA change with identical code', 'the existing certification, reused (#301); no wave'),
            ('Python, CI or documentation only', 'the static checks and the evidence-tool suite'))
    for i, (a, b) in enumerate(rows):
        c.text(54, 784 + i*36, a, 16, NAVY, True)
        c.text(420, 784 + i*36, b, 15)
    c.text(54, 960, 'A release needs an Excel run of the tagged commit itself; a retained record does not certify a later commit.', 15, NAVY)
    c.text(36, 1060, 'Documentation-only changes need no wave: the carried certification stays valid.', 17, NAVY)
    return c.done()


def verify_pipeline():
    n = 0
    for path, tokens in PIPE_TOKENS.items():
        text = ' '.join(read(path).split()).lower()
        for t in tokens:
            if ' '.join(t.split()).lower() not in text:
                raise ValueError(f'{path} no longer contains {t!r}')
            n += 1
    for f in ('benchmark/apply_excel_export.py', '.github/excel-evidence-policy.json', 'benchmark/check_excel_certification.py'):
        if not (ROOT / f).is_file():
            raise ValueError(f'Missing {f}')
    return f'pipeline: {n} statements found in the certification and CI documents'


BUILDERS = {'module-map': (fig_module_map, verify_module_map, 940),
            'call-flow': (fig_call_flow, verify_call_flow, 1150),
            'accuracy-tiers': (fig_tiers, verify_tiers, 1130),
            'evidence-pipeline': (fig_pipeline, verify_pipeline, 1100)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--check', action='store_true')
    parser.add_argument('--png', action='store_true')
    parser.add_argument('--verify', action='store_true', help='Check every drawn fact against the repository files')
    parser.add_argument('--only', choices=FIGURES)
    args = parser.parse_args()
    for name in ([args.only] if args.only else FIGURES):
        build, verify, height = BUILDERS[name]
        if args.verify:
            print('PASS:', verify())
        svg = build()
        svg_path, png_path = ROOT / f'assets/{name}.svg', ROOT / f'assets/{name}.png'
        if args.check:
            if svg_path.read_text(encoding='utf-8') != svg:
                raise SystemExit(f'{name} SVG is stale')
        else:
            svg_path.write_text(svg, encoding='utf-8')
        if args.png:
            import cairosvg
            rendered = cairosvg.svg2png(bytestring=svg.encode(), output_width=2*W, output_height=2*height)
            if args.check:
                if png_path.read_bytes() != rendered:
                    raise SystemExit(f'{name} PNG is stale')
            else:
                png_path.write_bytes(rendered)
    print('PASS: wiki diagrams')


if __name__ == '__main__':
    main()
