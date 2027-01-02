"""
The modelled routes of the property checks (#332).

Each Route joins four things:

  * the Python port of what a public VBA function computes, written in the
    study folders and called here with the arguments the VBA forms;
  * the public functions it stands for (``roots``), from which source_digest
    collects every VBA procedure and constant they can reach;
  * a sampler: a seeded stream of cases, each one parameter tuple and the
    values of the first argument to evaluate, always including the Doubles on
    either side of every seam between two algorithms;
  * the largest distance from Excel, in units in the last place, the port may
    show on the main grid (``max_ulps``). Two or more units above what was
    measured: Log and Exp of the C library differ in the last place between
    computers.

A port is not evidence of what Excel returns. check_model_properties.py admits
a route only while its sources are the recorded ones and its distance from the
committed Excel observations is within max_ulps. Where a port does not cover a
branch it raises NotModelled: the case is counted, never guessed.
"""
import hashlib
import math
import os
import re
import sys
from collections import namedtuple

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
for _folder in ("beta_balanced_survival", "normal_tail_study", "student_t_far_tail_study",
                "student_t_large_df_study", "beta_large_shape_pair_study",
                "gamma_route_study", "gamma_inverse_scale_study"):
    sys.path.insert(0, os.path.join(HERE, _folder))
sys.path.insert(0, HERE)
import _ibeta  # noqa: E402
import _igamma  # noqa: E402
import vba_code_identity  # noqa: E402
import beta_route_model as BM  # noqa: E402
import fast_route as FR  # noqa: E402
import inv_scale_model as IS  # noqa: E402
import kernel_model as KM  # noqa: E402
import ls_model as LS  # noqa: E402
import production_route_model as LDF  # noqa: E402
import tt_model as TT  # noqa: E402

NotModelled = BM.NotModelled
X, D = BM.X, BM.D                       # VBA's 64-bit intermediate and its store to a Double
MIN_NORMAL = sys.float_info.min
REFERENCE_DPS = 40

Route = namedtuple("Route", "name roots functions sample regime reference max_ulps pairs inverses")
Case = namedtuple("Case", "params xs")


# --------------------------------------------------------------------------
# What the VBA source of a route is

_PROCEDURE = re.compile(r"^(?:(?:Public|Private|Friend) )?(?:Static )?(?:Function|Sub|Property \w+) (\w+)", re.I)
_END = re.compile(r"^End (?:Function|Sub|Property)$", re.I)
_BLOCK = re.compile(r"^(?:(?:Public|Private) )?(?:Type|Enum) \w+$", re.I)
_BLOCK_END = re.compile(r"^End (?:Type|Enum)$", re.I)
_DECLARED = re.compile(r"^(?:Public|Private|Dim|Global) (?:Const )?(\w+)", re.I)
_WORD = re.compile(r"[A-Za-z_]\w*")


def _units(name, raw):
    """(names it defines, its code) for every procedure and declaration of a module."""
    units, block, closing, names = [], None, None, None
    for kind, code in vba_code_identity.code_stream(raw):
        if block is not None:
            block.append(code)
            if closing is _BLOCK_END:
                names |= set(_WORD.findall(code)[:1])
            if closing.match(code):
                units.append((frozenset(n.lower() for n in names), f"{name}\n" + "\n".join(block)))
                block = None
            continue
        procedure = _PROCEDURE.match(code)
        if procedure:
            block, closing, names = [code], _END, {procedure.group(1)}
        elif _BLOCK.match(code):
            block, closing, names = [code], _BLOCK_END, {code.split()[-1]}
        else:
            declared = _DECLARED.match(code)
            if declared:
                units.append((frozenset({declared.group(1).lower()}), f"{name}\n{code}"))
    return units


def read_sources(root=ROOT):
    """Every unit of every library module, by lower-case name."""
    folder = os.path.join(root, "src", "modules")
    index = {}
    for name in sorted(os.listdir(folder)):
        if name.endswith(".bas"):
            with open(os.path.join(folder, name), "rb") as f:
                for names, text in _units(name, f.read()):
                    for n in names:
                        index.setdefault(n, []).append(text)
    return index


def source_digest(roots, index):
    """SHA-256 of all the code the public functions can reach.

    The reach is by name: a procedure, constant, type or module variable
    counts as soon as its name occurs. That may take in too much and never
    too little. Comments and layout do not count."""
    seen, texts, queue = set(), set(), [r.lower() for r in roots]
    for r in queue:
        if r not in index:
            raise RuntimeError(f"{r} is not in src/modules")
    while queue:
        name = queue.pop()
        if name in seen:
            continue
        seen.add(name)
        for text in index[name]:
            texts.add(text)
            queue += [w for w in {w.lower() for w in _WORD.findall(text)} if w in index and w not in seen]
    return hashlib.sha256("\n\n".join(sorted(texts)).encode()).hexdigest(), len(texts)


# --------------------------------------------------------------------------
# Sampling helpers

def around(x, steps=2):
    """x and the Doubles next to it on both sides."""
    out, low, high = [x], x, x
    for _ in range(steps):
        low, high = math.nextafter(low, -math.inf), math.nextafter(high, math.inf)
        out += [low, high]
    return out


def log_uniform(rng, low, high):
    return 10.0 ** rng.uniform(math.log10(low), math.log10(high))


def _xs(values, keep):
    return tuple(sorted({v for v in values if math.isfinite(v) and keep(v)}))


# --------------------------------------------------------------------------
# Normal family

def _normal(function):
    def model(*args):
        return KM.public(function, args)[0]
    return model


def _normal_sample(rng):
    while True:
        xs = [rng.uniform(-6, 6) for _ in range(6)] + around(rng.uniform(-37, 37)) + around(0.0)
        xs += around(rng.choice((-1, 1)) * KM.COEFFICIENTS["raw"]["split"])
        xs += around(rng.choice((-1, 1)) * rng.randrange(1, 9000) / 256.0)      # the split exponential
        xs += [rng.choice((-1, 1)) * v for v in (5e-324, 1e-300, 1e300)]
        yield Case((), _xs(xs, lambda v: True))


def _probabilities(rng):
    p = [rng.random() for _ in range(5)] + around(0.02425) + around(0.97575) + around(0.5)
    p += around(log_uniform(rng, 1e-300, 1e-2)) + [1.0 - log_uniform(rng, 1e-15, 1e-2)]
    p += around(KM.CENTRAL_RESIDUAL_P) + around(1.0 - KM.CENTRAL_RESIDUAL_P)
    p += [0.5 + rng.choice((-1, 1)) * log_uniform(rng, 1e-15, 1e-2)]
    return _xs(p, lambda v: 0.0 < v < 1.0)


def _inverse_sample(rng):
    while True:
        yield Case((), _probabilities(rng))


def _location_scale_sample(rng):
    """Within the central region the Normal and Lognormal contracts name."""
    while True:
        mean, sd = rng.uniform(-3, 3), rng.uniform(0.25, 4)
        yield Case((mean, sd), _xs([mean + sd * rng.uniform(-4, 4) for _ in range(8)]
                                   + around(mean + sd * rng.uniform(-3.9, 3.9)), lambda v: True))


def _lognormal_sample(rng):
    while True:
        mean, sd = rng.uniform(-1, 1), rng.uniform(0.25, 2)
        yield Case((mean, sd), _xs([math.exp(mean + sd * rng.uniform(-3.5, 3.5)) for _ in range(8)]
                                   + around(math.exp(mean + sd * rng.uniform(-3.4, 3.4))), lambda v: v > 0))


def _central_probabilities(rng):
    return _xs([rng.uniform(0.025, 0.5) for _ in range(8)] + around(rng.uniform(0.03, 0.49)),
               lambda v: 0.0 < v < 1.0)


def _normal_location_scale_inverse_sample(rng):
    """The mean is at least three standard deviations from zero: where the
    quantile Mean + StdDev * z cancels to almost zero, the rounding of the sum
    is large relative to it whatever the inverse does."""
    while True:
        sd = rng.uniform(0.25, 2)
        yield Case((rng.choice((-1, 1)) * sd * rng.uniform(3, 8), sd), _central_probabilities(rng))


def _lognormal_inverse_sample(rng):
    while True:
        yield Case((rng.uniform(-1, 1), rng.uniform(0.25, 2)), _central_probabilities(rng))


def _normal_z(function, args):
    if function.startswith("NormalStandard"):
        return mp.mpf(args[0])
    x = mp.log(mp.mpf(args[0])) if function.startswith("Lognormal") else mp.mpf(args[0])
    return (x - mp.mpf(args[1])) / mp.mpf(args[2])


def _normal_reference(function, args):
    z = _normal_z(function, args)
    z = z if function.endswith("Survival") else -z
    if abs(z) > 1e6:                                        # beyond what mpmath's erfc accepts
        return mp.mpf(0 if z > 0 else 1)
    return mp.erfc(z / mp.sqrt(2)) / 2


def _all(function, args):
    return "all"


def _normal_inverse_regime(function, args):
    q = min(args[0], 1.0 - args[0])
    if q <= 1e-13:
        return "deep_tail"
    if q < 1e-11:
        return "split_boundary"
    return "all" if q >= 0.01 else ""


# --------------------------------------------------------------------------
# Beta and F

def _shape_xs(rng, centre, sd, low, high):
    return ([centre + sd * rng.uniform(-6, 6) for _ in range(4)]
            + around(centre + sd * rng.uniform(-4, 4), 1)
            + [low, high])


def _beta_shapes(rng):
    """A + B up to 1E6, half of the cases with shapes of one size."""
    total = log_uniform(rng, 1.2, rng.choice((1e3, 1e5, 1e6)))
    share = rng.uniform(0.1, 0.9) if rng.random() < 0.5 else log_uniform(rng, 1e-5, 0.5)
    if rng.random() < 0.2:                                  # either side of the pair route's seam
        total = rng.choice(around(1e5, 1))
        a = math.floor(total * share)
        return max(a, 0.5), total - max(a, 0.5)
    a, b = max(0.5, total * share), max(0.5, total * (1 - share))
    return (a, b) if rng.random() < 0.5 else (b, a)


def _beta_sample(rng):
    while True:
        a, b = _beta_shapes(rng)
        mean = a / (a + b)
        sd = math.sqrt(mean * (1 - mean) / (a + b + 1))
        xs = _shape_xs(rng, mean, sd, 5e-324, 1.0 - 2.0 ** -53)
        xs += around((a + 1) / (a + b + 2), 1)              # direct or reflected fraction
        yield Case((a, b), _xs(xs, lambda v: 0.0 < v < 1.0))


def _beta_regime(function, args):
    x, a, b = args
    sd = math.sqrt(0.25 / (a + b + 1))
    if min(a, b) >= 1e2 and max(a, b) <= 1e6 and abs(x - 0.5) <= sd:
        return "large_shape"
    return "balanced" if min(a, b) / max(a, b) >= 0.1 else "unbalanced"


def _beta_reference(function, args):
    x, a, b = args
    return (_ibeta.ibeta_upper if function.endswith("Survival") else _ibeta.ibeta)(x, a, b)


def _f_model(upper):
    def model(x, d1, d2):
        if x <= 0.0:
            return 1.0 if upper else 0.0
        a, b = 0.5 * d1, 0.5 * d2
        if a + b >= LS.MIN_SHAPE:
            pairs = LS.f_pairs(x, d1, d2)
            if pairs is not None:
                u, v = pairs
                value = LS.regularized_pair(v, u, b, a) if upper else LS.regularized_pair(u, v, a, b)
                if value is not None:
                    return min(max(value, 0.0), 1.0)
        u, v = _logistic(D(X(math.log(x)) + X(math.log(d1)) - X(math.log(d2))))
        return BM.beta_regularized(v, u, b, a, pair=True) if upper \
            else BM.beta_regularized(u, v, a, b, pair=True)
    return model


def _exp(v):
    """PROB_TryExp; an overflow leaves the caller's branch."""
    try:
        return math.exp(v)
    except OverflowError:
        raise NotModelled("exponential overflow") from None


def _logistic(log_ratio):
    """PROB_TF_LogisticPair: (r / (1 + r), 1 / (1 + r)) from Log(r)."""
    small = _exp(-abs(log_ratio))
    denominator = D(1 + X(small))
    one, other = D(1 / X(denominator)), D(X(small) / X(denominator))
    return (one, other) if log_ratio >= 0 else (other, one)


def _f_sample(rng):
    while True:
        top = rng.choice((1e3, 1e5))
        d1, d2 = log_uniform(rng, 1, top), log_uniform(rng, 1, top)
        if rng.random() < 0.2:                              # either side of the pair route's seam
            d1 = float(rng.randrange(1000, 100000))
            d2 = 2e5 - d1 - rng.choice((0.0, 1.0))
            if d2 > 1e5:
                d1, d2 = 1e5, 1e5 - rng.choice((0.0, 1.0))
        spread = math.sqrt(2 / d1 + 2 / d2)
        xs = [math.exp(rng.gauss(0, min(2 * spread, 3))) for _ in range(5)]
        xs += around(math.exp(rng.gauss(0, min(spread, 2))), 1) + around(d2 / d1, 1)
        xs += around((d2 / d1) * (d1 + 2) / (d2 + 2), 1) + [5e-324, 1e-300, 1e300]
        yield Case((d1, d2), _xs(xs, lambda v: v > 0))


def _f_regime(function, args):
    return "validated" if max(args[1:]) <= 1e5 else "envelope_domain"


def _f_reference(function, args):
    return (_ibeta.f_sf if function.endswith("Survival") else _ibeta.f_cdf)(*args)


# --------------------------------------------------------------------------
# Student t

T_NEAR_ONE_BELOW = 16.0
T_LARGE_DF = 1e5


def _t_near_one(t, df):
    """PROB_TryBetaLowerNearOne at the arguments PROB_TryStudentTTail forms, halved."""
    square = D(X(t) * X(t))
    y = D(X(square) / (X(df) + X(square)))
    a, b = 0.5 * df, 0.5
    if not 0.0 < y < 0.5 or a + b < BM.C["PROB_IBETA_LOADER_MIN_SHAPE"]:
        return None
    x = D(1 - X(y))
    if not X(x) < (X(a) + 1) / (X(a) + X(b) + 2):
        return None
    log_x, log_y = math.log(x), math.log(y)
    factor = _exp(D(X(BM.beta_log_pdf(x, y, a, b, log_x, log_y)) + X(log_x) + X(log_y)))
    if factor <= 0.0:
        return None
    fraction = TT._fraction(a, b, TT.P.two_sum(1.0, -y))
    if fraction is None:
        return None
    return 0.5 * min(max(D(X(factor) * X(fraction) / X(a)), 0.0), 1.0)


def t_tail(t, df):
    """PROB_TryStudentTTail(|t|, df) in the order of its branches."""
    if t == 0.0:
        return 0.5
    if D(2 * X(math.log(t)) + X(BM.log1p(df)) - X(math.log(df))) <= math.log(1e-8):
        curvature = math.exp(D(2 * X(math.log(t)) + X(BM.log1p(df)) - X(math.log(df))))
        correction = D(1 - X(curvature) / 6 + X(curvature) * X(curvature) * (X(df) + 3) / (40 * (X(df) + 1)))
        density = TT.D.student_t_density(0.0, df)
        return max(D(X(0.5) - X(D(X(D(X(density) * X(t))) * X(correction)))), 0.0)
    if df == 1.0:
        return D(X(0.5) - X(math.atan(t)) / X(math.pi)) if t <= 1.0 else D(X(math.atan(1.0 / t)) / X(math.pi))
    if df == 2.0:
        if t <= 1.0:
            s = math.sqrt(D(2 + X(t) * X(t)))
            return D(1 / (X(s) * (X(s) + X(t))))
        inverse = 1.0 / t
        s = math.sqrt(D(1 + 2 * X(inverse) * X(inverse)))
        return D(X(inverse) * X(inverse) / (X(s) * (X(s) + 1)))
    if LDF.in_region(t, df):
        return LDF.route_tail(t, df)
    if t <= (1e100 if df >= T_LARGE_DF else T_NEAR_ONE_BELOW):
        value = _t_near_one(t, df)
        if value is not None:
            return value
    if df < T_LARGE_DF and t > T_NEAR_ONE_BELOW:
        value = TT.pair_tail(t, df)
        if value is not None:
            return value
    y, x = _logistic(D(2 * X(math.log(t)) - X(math.log(df))))
    return 0.5 * BM.beta_regularized(x, y, 0.5 * df, 0.5, pair=True)


def _t_model(upper):
    def model(t, df):
        tail = t_tail(abs(t), df)
        return tail if (t >= 0 if upper else t < 0) else 1.0 - tail
    return model


def _t_sample(rng):
    while True:
        df = rng.choice((log_uniform(rng, 1, 1e8), log_uniform(rng, 1, 1e4), float(rng.randrange(1, 200)),
                         1.0, 2.0, rng.choice(around(1999.0, 1)), rng.choice(around(1e5, 1))))
        sign = rng.choice((-1.0, 1.0))
        xs = [rng.uniform(-8, 8) for _ in range(5)] + [sign * log_uniform(rng, 1e-6, 1e3)]
        for seam in (8.0, 16.0, 1.0, math.sqrt(3 * df / (df + 2)),
                     math.sqrt(1e-8 * df / (df + 1))):
            xs += around(sign * seam, 1)
        xs += [0.0, sign * 5e-324, sign * 1e-300, sign * 1e300]
        yield Case((df,), _xs(xs, lambda v: True))


def _t_regime(function, args):
    return "envelope_domain" if args[1] >= T_LARGE_DF and abs(args[0]) <= 8 else "all"


def _t_reference(function, args):
    t, df = args
    return _ibeta.t_cdf(-t if function.endswith("Survival") else t, df)


# --------------------------------------------------------------------------
# Gamma and Chi-square

def _ratio_tails(shape, log_ratio):
    """PROB_TryPositiveRatioTails: (P, Q) from the logarithm of the ratio."""
    if shape > 4.0:
        return 0.0, 1.0
    log_p = D(X(shape) * X(log_ratio) - X(IS.log_gamma1p(shape)))
    p = math.exp(log_p)
    return p, (1.0 if p == 0.0 else -math.expm1(log_p))


def _gamma_tails(shape, x):
    try:
        return FR.routed(shape, x)
    except ArithmeticError as exc:
        raise NotModelled(f"Gamma route: {type(exc).__name__}") from None


def _gamma_model(upper):
    def model(x, shape, scale):
        if x <= 0.0:
            return 1.0 if upper else 0.0
        z = x / scale
        if not math.isfinite(z):
            return 0.0 if upper else 1.0
        recover = z == 0.0
        if not upper and 0.0 < z < MIN_NORMAL / 4096.0:
            exact = z * scale == x and (x >= MIN_NORMAL or scale == math.floor(scale))
            recover = not exact
        tails = _ratio_tails(shape, D(X(math.log(x)) - X(math.log(scale)))) if recover \
            else _gamma_tails(shape, z)
        return tails[1 if upper else 0]
    return model


def _chi_model(upper):
    def model(x, df):
        if x <= 0.0:
            return 1.0 if upper else 0.0
        z = 0.5 * x
        recover = z == 0.0 or (not upper and z < MIN_NORMAL / 4096.0 and 2.0 * z != x)
        tails = _ratio_tails(0.5 * df, D(X(math.log(x)) - X(math.log(2.0)))) if recover \
            else _gamma_tails(0.5 * df, z)
        return tails[1 if upper else 0]
    return model


def _gamma_cases(rng, factor):
    """(shape, X at unit scale): one case in twelve with a large, slow shape."""
    while True:
        shape = log_uniform(rng, 1e4, 1e6) if rng.random() < 1 / 12 else log_uniform(rng, 1e-3, 1e4)
        if rng.random() < 0.25:
            shape = float(max(1, round(shape * factor))) / factor
        sd = math.sqrt(shape)
        xs = [shape + sd * rng.uniform(-6, 8) for _ in range(3)] + around(shape + 1.0, 1)
        xs += [shape * log_uniform(rng, 1e-3, 1), 5e-324, 1e-310, 1e-300]
        if shape < 1e3:
            xs.append(shape * log_uniform(rng, 1, 30))
        yield shape, xs


def _gamma_sample(rng):
    for shape, xs in _gamma_cases(rng, 1):
        scale = rng.choice((1.0, 2.0 ** rng.randrange(-9, 9)))         # exact, so X stays the drawn one
        yield Case((shape, scale), _xs([x * scale for x in xs], lambda v: v > 0))


def _chi_sample(rng):
    for shape, xs in _gamma_cases(rng, 2):
        yield Case((2.0 * shape,), _xs([2.0 * x for x in xs], lambda v: v > 0))


def _gamma_z(function, args):
    return (mp.mpf(args[0]) / 2, mp.mpf(args[1]) / 2) if function.startswith("ChiSquare") \
        else (mp.mpf(args[0]) / mp.mpf(args[2]), mp.mpf(args[1]))


def _gamma_reference(function, args):
    z, shape = _gamma_z(function, args)
    value, side, _route, _n = _igamma.reg_incomplete(shape, z)
    return value if (side == "Q") == function.endswith("Survival") else 1 - value


def _gamma_regime(function, args):
    if function.startswith("ChiSquare"):
        z = 0.5 * args[0]
        special = "envelope_domain" if args[1] >= 1e6 and abs(args[0] - args[1]) <= math.sqrt(2 * args[1]) else "all"
    else:
        z, shape = args[0] / args[2], args[1]
        near = abs(z - shape) <= math.sqrt(shape)
        special = "large_shape" if near and 1e2 <= shape <= 1e6 else "extreme_shape" if near and shape > 1e6 else "all"
    if z == 0.0 and function.endswith("Survival"):
        return "positive_ratio_hard_underflow"
    if z < MIN_NORMAL and function.endswith("Cumulative"):
        return "positive_ratio_subnormal"
    return special


def _gamma_inverse(p, shape, scale):
    """K_STATS_Gamma_InverseCumulative where the quantile is formed in log space."""
    if not IS.uses_log_2(p, shape):
        raise NotModelled("Gamma inverse solver")
    value = IS.candidate_2(p, shape, scale)
    if value is None:
        raise NotModelled("quantile overflow")
    return value


def _gamma_inverse_sample(rng):
    while True:
        shape = log_uniform(rng, 1e-3, 5)
        # the crossover is a unit quantile of exp(-40): P there is about exp(-40 shape)
        top = min(math.exp(-40.0 * shape), 0.5)
        low = max(math.exp(-680.0 * shape), 1e-300)
        if not low < top:
            continue
        crossover = rng.uniform(0.98, 1.0) * top
        yield Case((shape, 2.0 ** rng.randrange(-9, 9)),
                   _xs([log_uniform(rng, low, top) for _ in range(6)] + around(crossover), lambda v: 0 < v < 1))


# --------------------------------------------------------------------------
# The routes

def _public(*names):
    return tuple("K_STATS_" + n for n in names)


def _route(name, functions, sample, regime, reference, max_ulps, inverses=()):
    names = tuple(functions)
    bases = {n.rsplit("_", 1)[0] for n in names}
    pairs = tuple((f"{b}_Cumulative", f"{b}_Survival") for b in sorted(bases) if f"{b}_Survival" in names)
    return Route(name, _public(*names), functions, sample, regime, reference, max_ulps, pairs, inverses)


def _tails(base, model):
    return {f"{base}_Cumulative": model(False), f"{base}_Survival": model(True)}


def _normals(base, *surfaces):
    return {f"{base}_{s}": _normal(f"{base}_{s}") for s in surfaces}


_FORWARD = ("Cumulative", "Survival")
_INVERSE = ("InverseCumulative", "InverseSurvival")
_STANDARD = _normals("NormalStandard", *_FORWARD)

# The last field of an inverse's route pairs it with the function that takes its
# quantile back to a probability.
ROUTES = (
    _route("normal", _STANDARD, _normal_sample, _all, _normal_reference, 4),
    _route("normal_location_scale", _normals("Normal", *_FORWARD), _location_scale_sample, _all,
           _normal_reference, 4),
    _route("lognormal", _normals("Lognormal", *_FORWARD), _lognormal_sample, _all, _normal_reference, 4),
    _route("normal_inverse", _normals("NormalStandard", *_INVERSE), _inverse_sample,
           _normal_inverse_regime, _normal_reference, 6,
           (("NormalStandard_InverseCumulative", "NormalStandard_Cumulative"),
            ("NormalStandard_InverseSurvival", "NormalStandard_Survival"))),
    _route("normal_location_scale_inverse", _normals("Normal", *_INVERSE),
           _normal_location_scale_inverse_sample, _normal_inverse_regime, _normal_reference, 6,
           (("Normal_InverseCumulative", "Normal_Cumulative"),
            ("Normal_InverseSurvival", "Normal_Survival"))),
    _route("lognormal_inverse", _normals("Lognormal", *_INVERSE), _lognormal_inverse_sample,
           _normal_inverse_regime, _normal_reference, 6,
           (("Lognormal_InverseCumulative", "Lognormal_Cumulative"),
            ("Lognormal_InverseSurvival", "Lognormal_Survival"))),
    _route("beta", {"Beta_Cumulative": BM.beta_cumulative, "Beta_Survival": BM.beta_survival},
           _beta_sample, _beta_regime, _beta_reference, 4),
    _route("f", _tails("F", _f_model), _f_sample, _f_regime, _f_reference, 4),
    _route("student_t", _tails("StudentT", _t_model), _t_sample, _t_regime, _t_reference, 8),  # 6 measured (#626)
    _route("gamma", _tails("Gamma", _gamma_model), _gamma_sample, _gamma_regime, _gamma_reference, 4),
    _route("chi_square", _tails("ChiSquare", _chi_model), _chi_sample, _gamma_regime, _gamma_reference, 4),
    _route("gamma_inverse_log", {"Gamma_InverseCumulative": _gamma_inverse}, _gamma_inverse_sample,
           _all, _gamma_reference, 4,
           (("Gamma_InverseCumulative", "Gamma_Cumulative"),)),
)


def by_name(name):
    return next(r for r in ROUTES if r.name == name)


def model_of(function):
    """The model of a function, whichever route holds it."""
    return next(r.functions[function] for r in ROUTES if function in r.functions)


def route_of(function):
    return next(r for r in ROUTES if function in r.functions)
