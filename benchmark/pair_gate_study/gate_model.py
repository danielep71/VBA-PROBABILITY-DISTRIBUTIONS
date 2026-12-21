"""
#513: the mass functions and densities with the pair route taken only where
the route in one Double is not accurate enough.

Since #498, #501, #496 and #504 these functions take the pair route at every
argument, and cost 7 to 32 times the route in one Double
(../pair_route_cost/RESULT.md). The route in one Double loses digits as the
logarithm of the result and the shapes grow; it is within 1E-13 while both
are moderate. The rule:

    the route in one Double gives the logarithm L of the result first;
    the pair route answers when abs(L) >= LOG_GATE, or when the shape is at
    or above the function's SHAPE_GATE; the route in one Double elsewhere.

The shape is n for the Binomial mass, r + x for the Negative Binomial, the
population for the Hypergeometric, A + B for the Beta density,
(d1 + d2) / 2 for the F density, and the shape for the Gamma density (df / 2
for the Chi-square density, which takes the Gamma route). The Poisson and
Geometric masses and the Student t density have no shape gate.

This file is a model in plain binary64, on the ports of the earlier studies;
"today" is the pair route as it stands, "before" the route in one Double.
None is bit-faithful to Excel.
"""
import math
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(BENCH, "negative_binomial_pair_study"))
import nb_study as S7  # noqa: E402

NB, H, D, P = S7.NB, S7.S6.H, S7.S5.D, S7.P
LOG_GATE = 60.0
SHAPE_GATE = {"Binomial_PMF": 1e4, "NegativeBinomial_PMF": 1e4,
              "Hypergeometric_PMF": 1e4, "Beta_Density": 1e4, "F_Density": 1e3,
              "Gamma_Density": 1e3, "ChiSquare_Density": 1e3}


def shape(fn, args):
    """The shape the gate reads, or None for a function without a shape gate."""
    if fn == "Binomial_PMF":
        return args[1]
    if fn == "NegativeBinomial_PMF":
        return args[1] + args[0]
    if fn == "Hypergeometric_PMF":
        return args[3]
    if fn == "Beta_Density":
        return args[1] + args[2]
    if fn == "F_Density":
        return 0.5 * (args[1] + args[2])
    if fn == "Gamma_Density":
        return args[1]
    if fn == "ChiSquare_Density":
        return 0.5 * args[1]
    return None


def _route(fn, args, pair):
    """The value of one route; ValueError where the model has none."""
    if fn == "Poisson_PMF":
        return P.poisson_pmf(*args, rule=pair)
    if fn == "Binomial_PMF":
        return P.binomial_pmf(*args, rule=pair)
    if fn == "Gamma_Density":
        return P.gamma_density(*args, rule=pair)
    if fn == "ChiSquare_Density":
        return P.chisquare_density(*args, rule=pair)
    if fn == "Beta_Density":
        return D.beta_density(*args, rule=pair)
    if fn == "F_Density":
        return D.f_density(*args, rule=pair)
    if fn == "StudentT_Density":
        return D.student_t_density(*args, rule=pair)
    if fn == "NegativeBinomial_PMF":
        return NB.negative_binomial_pmf(*args, rule=pair)
    if fn == "Geometric_PMF":
        return NB.geometric_pmf(*args, rule=pair)
    if fn == "Hypergeometric_PMF":
        return H.hypergeometric_pmf(*args, rule=pair)
    raise KeyError(fn)


def pair_needed(fn, args, value_one_double):
    """Whether the rule sends (fn, args) to the pair route."""
    if value_one_double <= 0.0 or abs(math.log(value_one_double)) >= LOG_GATE:
        return True
    s = shape(fn, args)
    return s is not None and s >= SHAPE_GATE[fn]


def value(fn, args, rule=True):
    """The library's value: with the rule, the gated route; without it, today's pair route."""
    if not rule:
        return _route(fn, args, True)
    one = _route(fn, args, False)
    return _route(fn, args, True) if pair_needed(fn, args, one) else one


def one_double(fn, args):
    return _route(fn, args, False)
