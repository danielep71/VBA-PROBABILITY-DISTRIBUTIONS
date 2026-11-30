"""
#495: the regularized incomplete beta at large shapes, with its two arguments,
the logarithm of its prefactor and its continued fraction carried as pairs of
Doubles.

From A + B = 1E5 the library's incomplete beta loses the last digits in two
places. The continued fraction in one Double stagnates: its increment rounds
to one while the fraction is still short of its limit, by up to 3E-12 at
A + B = 1E8. And the prefactor is taken at arguments rounded to one Double
each, which the shape multiplies.

The candidate, where A + B >= 1E5:

    the smaller of X and Y is taken as given; the other is one minus it,
    formed exactly as a pair
    core  = Log(X^A Y^B / Beta(A, B))                       as a pair (#501)
    below the mean:  I = Exp(core) * CF(A, B; X) / A
    from the mean:   I = 1 - Exp(core) * CF(B, A; Y) / B

with CF the pair continued fraction of #35. For the F distribution the two
arguments are formed as pairs from r = X d1 / d2, as the F density of #501
forms them.

This file is a model in plain binary64. "today" is
../beta_balanced_survival/beta_route_model.py; the Beta core is that of
../density_pair_study and the fraction that of
../f_inverse_large_df_study/fix_comparison. None is bit-faithful to Excel.
"""
import math
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(BENCH, "student_t_far_tail_study"))
import tt_model as TT  # noqa: E402

D, P, A8 = TT.D, TT.P, TT.A8
forward = A8.forward
MIN_SHAPE = 1e5          # A + B from which the rule is tried


def regularized_pair(x, y, a, b):
    """I_x(a, b) with x and y pairs, or None where the pair route declines."""
    if not D._in_range(a, b):
        return None
    core = D._beta_core(x, y, a, b)
    if core is None:
        return None
    factor = D._exp(core)
    if x[0] < (a + 1.0) / (a + b + 2.0):
        fraction = TT._fraction(a, b, x)
        return None if fraction is None else factor * fraction / a
    fraction = TT._fraction(b, a, y)
    return None if fraction is None else 1.0 - factor * fraction / b


def complement_pairs(x, y):
    """(x, y) as pairs: the smaller as given, the other one minus it, exactly."""
    if x <= y:
        return (x, 0.0), P.two_sum(1.0, -x)
    return P.two_sum(1.0, -y), (y, 0.0)


def beta_regularized(x, y, a, b, rule=True):
    """PROB_TryBetaRegularized(X, Y, A, B)."""
    if rule and 0.0 < x < 1.0 and 0.0 < y < 1.0 and a + b >= MIN_SHAPE:
        value = regularized_pair(*complement_pairs(x, y), a, b)
        if value is not None:
            return min(max(value, 0.0), 1.0)
    return forward.beta_regularized(x, y, a, b)


def _logistic(log_ratio):
    """PROB_TF_LogisticPair: u = r / (1 + r) and v = 1 / (1 + r) from Log(r)."""
    if log_ratio >= 0:
        e = math.exp(-log_ratio)
        return 1.0 / (1.0 + e), e / (1.0 + e)
    ratio = math.exp(log_ratio)
    return ratio / (1.0 + ratio), 1.0 / (1.0 + ratio)


def f_pairs(x, d1, d2):
    """u and v as pairs from r = x d1 / d2, or None outside the range."""
    if not D._in_range(x, d1, d2) or not D._in_range(x / d2 * d1):
        return None
    r = P.div(P.two_prod(x, d1), (d2, 0.0))
    one_plus = P.add((1.0, 0.0), r)
    return P.div(r, one_plus), P.div((1.0, 0.0), one_plus)


def f_tail(x, d1, d2, upper=False, rule=True):
    """K_STATS_F_Cumulative, or K_STATS_F_Survival with upper."""
    a, b = 0.5 * d1, 0.5 * d2
    if rule and a + b >= MIN_SHAPE:
        pairs = f_pairs(x, d1, d2)
        if pairs is not None:
            u, v = pairs
            value = regularized_pair(v, u, b, a) if upper else regularized_pair(u, v, a, b)
            if value is not None:
                return min(max(value, 0.0), 1.0)
    u, v = _logistic(math.log(x) + math.log(d1) - math.log(d2))
    if upper:
        return beta_regularized(v, u, b, a, rule=False)
    return beta_regularized(u, v, a, b, rule=False)
