"""
#626: the incomplete beta below A + B = 1E5 with the continued fraction of
DiDonato and Morris and a corrected common factor.

Two parts of PROB_TryBetaRegularized lose digits there, and they are separate:

  fraction  the even part is not taken: the first denominator of the fraction
            in use is 1 - (A + B) X / (A + 1), which cancels next to the
            change of orientation X = (A + 1) / (A + B + 2);
  factor    X^A Y^B / Beta(A, B) is the exponential of a large logarithm,
            whose deviances are taken at N X and N Y rounded to one Double
            each and, beyond a tenth, by an expression that cancels.

The candidates, each a statement-by-statement copy of the prototype in
M_STATS_PROBDIST_BCF.bas:

  new_fraction  A. R. DiDonato and A. H. Morris, "Algorithm 708", ACM
                Transactions on Mathematical Software 18 (1992) 360-373, the
                continued fraction in lambda = A - (A + B) X, written here from
                its published coefficients. Every term of its denominator is
                positive where it is used; lambda is the one difference, and it
                is taken from the product N X with its rounding error;
  careful       the Loader factor with the rounding errors of N, N X and N Y
                carried to first order, and the deviance series taken to a
                half instead of a tenth;
  pair          the factor of PROB_TryBetaDensityPair, a pair of Doubles.

Plain binary64, not bit-faithful to Excel. "today" is
../beta_balanced_survival/beta_route_model.py.
"""
import math
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(BENCH, "beta_large_shape_pair_study"))
sys.path.insert(0, os.path.join(BENCH, "beta_balanced_survival"))
import beta_route_model as BM  # noqa: E402
import ls_model as LS  # noqa: E402

P = LS.P
SERIES_LIMIT = 0.5       # abs(x - m) / (x + m) below which the deviance is its series
STOP = 1e-15             # relative change at which the fraction stops
TINY_PRODUCT = 1e-290    # N X or N Y below which the careful factor declines
HALF_LOG_TWO_PI = BM.C["PROB_HALF_LOG_TWO_PI"]
MACH_EPS = 2.0 ** -52
VARIANTS = ("old", "fraction", "factor", "both", "lentz", "pair")


def deviance(x, m, m_low):
    """bd0(x, m + m_low): the series to SERIES_LIMIT, and m_low to first order."""
    d, s = x - m, x + m
    if abs(d) < SERIES_LIMIT * s:
        v = d / s
        v2 = v * v
        total = d * v
        ej = 2.0 * x * v
        for i in range(1, 1001):
            ej *= v2
            term = ej / (2.0 * i + 1.0)
            new = total + term
            done = new == total or abs(term) <= MACH_EPS * max(abs(new), 1.0)
            total = new
            if done:
                break
    else:
        total = x * math.log(x / m) - d
    return total + m_low * (1.0 - x / m)


def careful_factor(x, y, a, b):
    """(factor, its logarithm, lambda = A - N X), or None where it declines."""
    if x <= y:
        xp, yp = (x, 0.0), P.two_sum(1.0, -x)
    else:
        yp, xp = (y, 0.0), P.two_sum(1.0, -y)
    n = P.two_sum(a, b)
    mx, my = P.mul(n, xp), P.mul(n, yp)
    if mx[0] < TINY_PRODUCT or my[0] < TINY_PRODUCT:
        return None
    da, db = deviance(a, *mx), deviance(b, *my)
    high, low = P.two_sum(-da, -db)
    small = (0.5 * math.log(a * (b / n[0])) - HALF_LOG_TWO_PI - BM.stirling_error(a)
             - BM.stirling_error(b) + BM.stirling_error(n[0]))
    lam = (a - mx[0]) - mx[1] if x <= y else (my[0] - b) + my[1]
    factor = math.exp(high) * math.exp(small + low) if high > -745.0 else 0.0
    return factor, high + small, lam


def new_fraction(a, b, x, y, lam, lentz=False):
    """(value, steps) of the fraction whose product with the factor is I_x(a, b)."""
    shape_sum, one_y = a + b, 1.0 + y
    d = a + 1.0
    ratio = a / d
    first = ratio * (lam + 1.0)
    p0, p1, q0, value = 0.0, 1.0 / first, 1.0 / first, 1.0 / first
    c = math.inf
    for n in range(1, 100001):
        r = n * (b - n) * x / d
        alpha = ratio * ((shape_sum + (n - 1.0)) * x) * r
        d += 2.0
        ratio_next = (a + n) / d
        beta = n + r + ratio_next * (lam + 1.0 + n * one_y)
        ratio = ratio_next
        if lentz:
            q0 = 1.0 / (beta + alpha * q0)
            c = beta + alpha / c
            change = c * q0
            value *= change
            if abs(change - 1.0) <= STOP:
                return value, n
            continue
        scale = 1.0 / (beta + alpha * q0)
        new = (beta * p1 + alpha * p0) * scale
        if abs(new - value) <= STOP * new:
            return new, n
        p0, q0 = p1 * scale, scale
        p1 = value = new
    return None


def uses_loader(a, b):
    """PROB_IBetaUsesLoader: elsewhere the library keeps its literal form."""
    return a + b >= 1000.0 or min(a, b) >= 0.5


def variant(name, x, y, a, b):
    """I_x(a, b) by one candidate, or None where a part of it declines."""
    if name == "old":
        return BM.beta_regularized(x, y, a, b)
    careful = careful_factor(x, y, a, b) if uses_loader(a, b) else None
    if careful is None:
        return None
    factor, _, lam = careful
    if name == "fraction":
        lx, ly = math.log(x), math.log(y)
        factor = math.exp(BM.beta_log_pdf(x, y, a, b, lx, ly) + lx + ly)
    elif name == "pair":
        factor = _pair_factor(x, y, a, b)
        if factor is None:
            return None
    direct = x < (a + 1.0) / (a + b + 2.0)
    args = (a, b, x, y, lam) if direct else (b, a, y, x, -lam)
    if name == "factor":
        value = factor * BM.beta_continued_fraction(*args[:3])[0] / args[0]
    else:
        value = factor * new_fraction(*args, lentz=name == "lentz")[0]
    value = value if direct else 1.0 - value
    return min(max(value, 0.0), 1.0)


def _pair_factor(x, y, a, b):
    """The density of the pair route times X and Y, from the smaller argument, or None."""
    if x > y:
        x, y, a, b = y, x, b, a
    density = LS.D.beta_density_pair(x, a, b)
    return None if density is None else density * x * y


def tail(name, which, x, a, b):
    """Beta_Cumulative ("C") or Beta_Survival ("S") at x by one candidate."""
    if which == "C":
        return variant(name, x, 1.0 - x, a, b)
    return variant(name, 1.0 - x, x, b, a)
