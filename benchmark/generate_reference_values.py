#!/usr/bin/env python3
"""
generate_reference_values.py
============================================================================
Phase 1 of the reproducible accuracy harness for VBA-PROBABILITY-DISTRIBUTIONS.

Emits inputs and high-precision REFERENCE values for the main-grid surfaces
whose contracts are in accuracy_contracts.csv (special functions, normal,
T/Chi-square/F, continuous and discrete families, plus the deep-tail and
tiny-unbalanced regimes).

The reference column is computed with mpmath at 50 decimal digits. The
`observed_vba` column is left EMPTY: it is filled by the companion VBA export
macro (M_STATS_PROBDIST_ACCURACYEXPORT.bas) running inside Excel, because the
library under test is VBA and cannot be executed from Python. compute_errors.py
then joins the two and produces accuracy_summary.md.

NON-DESTRUCTIVE BY DEFAULT (#17). This script never writes the committed grid.
The committed probability_accuracy_grid.csv holds Excel observations that
cannot be regenerated, and rows promoted from study folders that this generator
does not emit; writing the generator output over it, as this script once did
by default, would blank every observation and delete those rows.

Usage:
    python generate_reference_values.py
        Report only. Builds the reference rows, fails on duplicate canonical
        keys, compares them with the committed grid, writes nothing.

    python generate_reference_values.py --out reference_rows.csv
        Also writes the reference rows (observed_vba blank) to a
        NON-authoritative file. Refused for the committed main or holdout grid
        and for any existing file that already carries observations.

    python generate_reference_values.py --digits 60

Authoritative changes to the committed grid go through the sanctioned tools,
each report-only unless --write and each preserving every observed_vba:

    promote_grid_rows.py     add rows (--allow-add), patch claim/metric/
                             expected_error (--patch-metadata), change a
                             reference (--accept-reference-changes COUNT
                             --reason), or retire rows (--retire ... --reason)
    migrate_references.py    audited reference replacement

Full reconstruction and byte-stable regeneration of the grid belong to #32.
"""
import argparse
import csv
import datetime as _dt
import json
import os
import sys

import mpmath as mp


# Reference oracle: evaluate log-Gamma directly rather than constructing
# Gamma(z) as an intermediate. mp.log(mp.gamma(z)) overflows mpmath's exponent
# range for small z and loses precision to cancellation near the zeros of
# Log(Gamma) at z = 1 and z = 2; mp.loggamma computes the contracted quantity
# itself. The elevated local precision is a margin, not an adaptive scheme:
# mpf separates exponent from mantissa, so loggamma(4.94E-324) needs no extra
# digits merely because its exponent is -324. The unary + rounds the result
# back to the generator's active precision on leaving the context.
_ORACLE_DPS = 110


def _loggamma(z):
    z = mp.mpf(z)
    with mp.workdps(max(mp.mp.dps, _ORACLE_DPS)):
        return +mp.loggamma(z)


def _loggamma_halfdiff(z):
    # Log(Gamma(Z + 1/2)) - Log(Gamma(Z)), no cancellation in the reference
    z = mp.mpf(z)
    with mp.workdps(max(mp.mp.dps, _ORACLE_DPS)):
        return +(mp.loggamma(z + mp.mpf("0.5")) - mp.loggamma(z))


def _stirling_error(n):
    # delta(N) = logGamma(N+1) - [ N*log(N) - N + 0.5*log(2*pi*N) ]
    n = mp.mpf(n)
    with mp.workdps(max(mp.mp.dps, _ORACLE_DPS)):
        return +(
            mp.loggamma(n + 1)
            - (n * mp.log(n) - n + mp.mpf("0.5") * mp.log(2 * mp.pi * n))
        )


def _logchoose(n, k):
    # Log(C(N,K)) = logGamma(N+1) - logGamma(K+1) - logGamma(N-K+1)
    n, k = mp.mpf(n), mp.mpf(k)
    with mp.workdps(max(mp.mp.dps, _ORACLE_DPS)):
        return +(
            mp.loggamma(n + 1)
            - mp.loggamma(k + 1)
            - mp.loggamma(n - k + 1)
        )


def _student_t_pdf(x, df):
    x, df = mp.mpf(x), mp.mpf(df)
    c = mp.gamma((df + 1) / 2) / (mp.sqrt(df * mp.pi) * mp.gamma(df / 2))
    return c * (1 + x * x / df) ** (-(df + 1) / 2)


def _student_t_cdf(x, df):
    x, df = mp.mpf(x), mp.mpf(df)
    # CDF via regularized incomplete beta; stable both tails
    xt = df / (df + x * x)
    ib = mp.betainc(df / 2, mp.mpf("0.5"), 0, xt, regularized=True) / 2
    return 1 - ib if x > 0 else ib


def _student_t_sf(x, df):
    # Direct upper tail; never 1 - cdf (which cancels for large x)
    x, df = mp.mpf(x), mp.mpf(df)
    xt = df / (df + x * x)
    half_ib = mp.betainc(df / 2, mp.mpf("0.5"), 0, xt, regularized=True) / 2
    return half_ib if x >= 0 else 1 - half_ib


def _bisect(f, a, b, tol=mp.mpf("1e-40"), maxit=400):
    a, b = mp.mpf(a), mp.mpf(b)
    fa, fb = f(a), f(b)
    if fa == 0:
        return a
    if fb == 0:
        return b
    if mp.sign(fa) == mp.sign(fb):
        raise ValueError("root not bracketed")
    for _ in range(maxit):
        m = (a + b) / 2
        fm = f(m)
        if fm == 0 or (b - a) / 2 < tol * (1 + abs(m)):
            return m
        if mp.sign(fm) == mp.sign(fa):
            a, fa = m, fm
        else:
            b, fb = m, fm
    return (a + b) / 2


def _student_t_ppf(p, df):
    p, df = mp.mpf(p), mp.mpf(df)
    if p == mp.mpf("0.5"):
        return mp.mpf(0)
    return _bisect(lambda t: _student_t_cdf(t, df) - p, mp.mpf("-1e7"), mp.mpf("1e7"))


def _chi2_cdf(x, df):
    x, df = mp.mpf(x), mp.mpf(df)
    return mp.gammainc(df / 2, 0, x / 2, regularized=True)


def _chi2_sf(x, df):
    x, df = mp.mpf(x), mp.mpf(df)
    return mp.gammainc(df / 2, x / 2, mp.inf, regularized=True)


def _chi2_ppf(p, df):
    p, df = mp.mpf(p), mp.mpf(df)
    hi = df * 100 + mp.mpf(1000)
    return _bisect(lambda x: _chi2_cdf(x, df) - p, mp.mpf("1e-30"), hi)


def _f_cdf(x, d1, d2):
    x, d1, d2 = mp.mpf(x), mp.mpf(d1), mp.mpf(d2)
    xt = d1 * x / (d1 * x + d2)
    return mp.betainc(d1 / 2, d2 / 2, 0, xt, regularized=True)


def _f_sf(x, d1, d2):
    # Direct upper tail via the beta symmetry 1 - I_x(a,b) = I_{1-x}(b,a)
    x, d1, d2 = mp.mpf(x), mp.mpf(d1), mp.mpf(d2)
    comp = d2 / (d1 * x + d2)  # = 1 - xt
    return mp.betainc(d2 / 2, d1 / 2, 0, comp, regularized=True)


def _f_ppf(p, d1, d2):
    p, d1, d2 = mp.mpf(p), mp.mpf(d1), mp.mpf(d2)
    return _bisect(lambda x: _f_cdf(x, d1, d2) - p, mp.mpf("1e-30"), mp.mpf("1e7"))


def logspace(lo, hi, n):
    lo, hi = mp.mpf(lo), mp.mpf(hi)
    return [mp.e ** (mp.log(lo) + (mp.log(hi) - mp.log(lo)) * i / (n - 1)) for i in range(n)]



def _phi(z):
    z = mp.mpf(z)
    return mp.e ** (-z * z / 2) / mp.sqrt(2 * mp.pi)


def _Phi(z):
    return mp.ncdf(mp.mpf(z))


def _Phi_sf(z):
    return mp.ncdf(-mp.mpf(z))


def _Phi_inv(p):
    p = mp.mpf(p)
    return _bisect(lambda z: _Phi(z) - p, mp.mpf("-40"), mp.mpf("40"))



def _gamma_pdf(x, k, th):
    x, k, th = mp.mpf(x), mp.mpf(k), mp.mpf(th)
    return x ** (k - 1) * mp.e ** (-x / th) / (th ** k * mp.gamma(k))


def _gamma_cdf(x, k, th):
    return mp.gammainc(mp.mpf(k), 0, mp.mpf(x) / mp.mpf(th), regularized=True)


def _gamma_sf(x, k, th):
    return mp.gammainc(mp.mpf(k), mp.mpf(x) / mp.mpf(th), mp.inf, regularized=True)


def _gamma_ppf(pq, k, th):
    k, th = mp.mpf(k), mp.mpf(th)
    return _bisect(lambda x: _gamma_cdf(x, k, th) - mp.mpf(pq), mp.mpf("1e-30"), k * th * 100 + 1000) 


def _beta_pdf(x, a, b):
    x, a, b = mp.mpf(x), mp.mpf(a), mp.mpf(b)
    return x ** (a - 1) * (1 - x) ** (b - 1) / mp.beta(a, b)


def _beta_cdf(x, a, b):
    return mp.betainc(mp.mpf(a), mp.mpf(b), 0, mp.mpf(x), regularized=True)


def _beta_sf(x, a, b):
    return mp.betainc(mp.mpf(a), mp.mpf(b), mp.mpf(x), 1, regularized=True)


def _beta_ppf(pq, a, b):
    a, b = mp.mpf(a), mp.mpf(b)
    return _bisect(lambda x: _beta_cdf(x, a, b) - mp.mpf(pq), mp.mpf("1e-30"), mp.mpf(1) - mp.mpf("1e-30"))


def _weibull_mean(k, lam):
    k, lam = mp.mpf(k), mp.mpf(lam)
    return lam * mp.gamma(1 + 1 / k)


def _weibull_var(k, lam):
    k, lam = mp.mpf(k), mp.mpf(lam)
    return lam ** 2 * (mp.gamma(1 + 2 / k) - mp.gamma(1 + 1 / k) ** 2)


_BETA_BAL = {"Beta_Density", "Beta_Cumulative", "Beta_Survival", "Beta_InverseCumulative"}
_F_VAL = {"F_Cumulative", "F_Survival", "F_InverseCumulative"}


# ---------------------------------------------------------------------------
# Binary64 argument canonicalisation
# ---------------------------------------------------------------------------
# Every accuracy reference must be evaluated at the exact binary64 value the VBA
# function receives, not at the decimal it was written from. The exporter parses
# each argument with Val(), so mp.mpf("0.85") is NOT what the library sees: it
# sees the Double nearest 0.85, about half an ulp away. At contracts of 1E-15 to
# 1E-13 that input rounding is the same order as the claimed output error, and in
# sensitive tails it amplifies - the deep NegativeBinomial survival moves by
# 1.09E-12 between the two.
#
# TWO LAYERS, and the distinction matters.
#
#   DESIGN LAYER      quantities that only SELECT test points - the mean and sd
#                     used to choose which integer k enters the grid, the
#                     binomial kmid/ktail, the hypergeometric mode. VBA never
#                     receives these; it receives the k they selected. They keep
#                     their historical semantics, because changing them would
#                     move test points and silently redesign the benchmark
#                     rather than repair the references.
#
#   EVALUATION LAYER  the final emitted arguments. These are canonicalised, so
#                     the reference is evaluated at exactly the Double VBA gets
#                     and the serialised argument denotes that same Double.
#
# Canonicalisation is therefore applied at the reference helpers and at row
# emission, NOT at parameter binding. Binding-time canonicalisation pushes it
# into the design layer and moves 28 NegativeBinomial test points.
# The helpers live in _binary64.py so every grid tool shares one definition
# (#32); D is the generator's historical name for as_reference_arg.
from _binary64 import as_reference_arg as D, format_double_arg  # noqa: E402


# Set while a quantile solver is bisecting. Canonicalisation must apply to the
# EMITTED arguments, never to a solver's trial point: snapping every trial x to
# a Double turns the objective into a step function, and the search then cannot
# resolve past one ulp. Measured before this guard existed: _chi2_ppf(0.5, 5)
# was wrong by 9.9E-17 against a 1E-40 bisection tolerance, and the four inverse
# families accounted for 18 of 25 GENERATOR_STALE rows.
_IN_SOLVER = [False]


def _canonical_args(f):
    """Wrap a reference helper so it evaluates at the binary64 arguments."""
    import functools

    @functools.wraps(f)
    def wrapped(*a, **k):
        if _IN_SOLVER[0]:
            return f(*a, **k)
        return f(*[D(v) for v in a], **k)
    return wrapped


def _solving(f):
    """Wrap a quantile helper: canonicalise ITS arguments once, then suspend
    canonicalisation for the duration of the solve."""
    import functools

    @functools.wraps(f)
    def wrapped(*a, **k):
        args = a if _IN_SOLVER[0] else [D(v) for v in a]
        _IN_SOLVER[0] = True
        try:
            return f(*args, **k)
        finally:
            _IN_SOLVER[0] = False
    return wrapped



# ---------------------------------------------------------------------------
# Promoted study evidence: LogGamma regimes and LogGamma1p
# ---------------------------------------------------------------------------
# These points are NOT a fresh ad-hoc list. They are the design points of
# benchmark/loggamma_regimes_study and benchmark/loggamma1p_study, whose 265
# references (all four study grids, holdouts included) were independently
# audited at the exact Val(token) Doubles and
# came back REFERENCE_CORRECT (see study_reference_audit.csv). Reproducing the
# same points here keeps the promotion traceable to the evidence that justifies
# it; promote_grid_rows.py verifies the match at binary64 keys before appending.
#
# Deliberately excluded from main-grid contract evidence:
#   LogGamma  reflection (5)   structural "must not move" evidence; the
#                              0.25 < Z < 0.5 branch is unchanged by Phase 1
#                              and is not one of the three active contracts
#   LogGamma1p subnormal_result (8)  the RESULT is subnormal there, so scaled
#                              error necessarily deteriorates; pooling it into
#                              `small` would corrupt the contract. It is the
#                              LogGamma1p.SubnormalResultRepresentability
#                              limitation, not contract evidence.
#   LogGamma1p lanczos_handover (7)  delegates to PROB_LogGamma and belongs to
#                              that kernel's contracts.
_LOGGAMMA_POINTS = [
    ('5e-324', "small_positive"),
    ('8e-323', "small_positive"),
    ('1e-322', "small_positive"),
    ('1e-320', "small_positive"),
    ('8.095e-320', "small_positive"),
    ('1e-318', "small_positive"),
    ('8.289046e-317', "small_positive"),
    ('1e-315', "small_positive"),
    ('8.487983164e-314', "small_positive"),
    ('1e-312', "small_positive"),
    ('8.691694759794e-311', "small_positive"),
    ('1e-310', "small_positive"),
    ('1e-308', "small_positive"),
    ('2.2250738585072014e-308', "small_positive"),
    ('1e-300', "small_positive"),
    ('1e-250', "small_positive"),
    ('1e-200', "small_positive"),
    ('1e-100', "small_positive"),
    ('1e-50', "small_positive"),
    ('1e-20', "small_positive"),
    ('9.9e-14', "small_positive"),
    ('1e-13', "small_positive"),
    ('2.7e-12', "small_positive"),
    ('3e-11', "small_positive"),
    ('1e-10', "small_positive"),
    ('1e-08', "small_positive"),
    ('1e-06', "small_positive"),
    ('0.0001', "small_positive"),
    ('0.001', "small_positive"),
    ('0.01', "small_positive"),
    ('0.02', "small_positive"),
    ('0.04', "small_positive"),
    ('0.05', "small_positive"),
    ('0.1', "small_positive"),
    ('0.125', "small_positive"),
    ('0.2', "small_positive"),
    ('0.24', "small_positive"),
    ('0.24999999999999997', "small_positive"),
    ('0.25', "small_positive"),
    ('0.5', "general"),
    ('0.5000000000000001', "general"),
    ('0.6', "general"),
    ('0.75', "general"),
    ('0.9', "near_zero"),
    ('0.99', "near_zero"),
    ('0.9999999999999999', "near_zero"),
    ('1.0', "near_zero"),
    ('1.0000000000000002', "near_zero"),
    ('1.01', "near_zero"),
    ('1.25', "general"),
    ('1.5', "general"),
    ('1.75', "general"),
    ('1.99', "near_zero"),
    ('1.9999999999999998', "near_zero"),
    ('2.0', "near_zero"),
    ('2.0000000000000004', "near_zero"),
    ('2.01', "near_zero"),
    ('2.5', "general"),
    ('3.0', "general"),
    ('5.0', "general"),
    ('10.0', "general"),
    ('100.0', "general"),
    ('1000000.0', "general"),
    ('1000000000000000.0', "general"),
    ('1e+30', "general"),
    ('1e+50', "general"),
]

_LOGGAMMA1P_POINTS = [
    ('1e-300', "small"),
    ('1e-200', "small"),
    ('1e-100', "small"),
    ('1e-50', "small"),
    ('1e-20', "small"),
    ('1e-17', "small"),
    ('1e-16', "small"),
    ('1.1102230246251565e-16', "small"),
    ('1e-15', "small"),
    ('1e-14', "small"),
    ('1e-13', "small"),
    ('1e-12', "small"),
    ('1e-11', "small"),
    ('1e-10', "small"),
    ('1e-09', "small"),
    ('1e-08', "small"),
    ('1e-07', "small"),
    ('1e-06', "small"),
    ('1e-05', "small"),
    ('0.0001', "small"),
    ('0.001', "small"),
    ('0.01', "small"),
    ('0.02', "small"),
    ('0.05', "small"),
    ('0.08', "small"),
    ('0.1', "small"),
    ('0.125', "small"),
    ('0.15', "small"),
    ('0.18', "small"),
    ('0.2', "small"),
    ('0.22', "small"),
    ('0.24', "small"),
    ('0.24999999999999994', "series_seam"),
    ('0.25', "series_seam"),
    ('0.25000000000000006', "series_seam"),
]



def _loggamma1p_reference(x):
    """Log(Gamma(1 + x)) for the LogGamma1p grid.

    mp.loggamma(1 + x) collapses for small x exactly as the VBA kernel would if
    it formed 1 + X: at the generator's working precision 1 + 1E-300 rounds to
    1 and the answer becomes 0. The precision must rise with the magnitude of x
    - the same adaptive rule the kernel exists to embody, applied to its own
    reference.
    """
    x = mp.mpf(x)
    if x == 0:
        return mp.mpf(0)
    need = mp.mp.dps + max(0, int(-mp.log10(abs(x))) + 20)
    with mp.workdps(need):
        return +mp.loggamma(1 + x)


def _loggamma_regime(z):
    """Argument-dependent regime for LogGamma.

    Log(Gamma(Z)) is exactly zero at Z = 1 and Z = 2, so a relative contract is
    ill-conditioned near them and undefined at them; those neighbourhoods are
    scored on absolute error instead. Below the series seam the small-positive
    branch applies. Everything else is `general`, where Abs(LogGamma(Z)) is
    bounded away from zero and relative error is meaningful.
    """
    z = mp.mpf(z)
    if z <= mp.mpf("0.25"):
        return "small_positive"
    if (mp.mpf("0.9") <= z <= mp.mpf("1.1")) or (mp.mpf("1.9") <= z <= mp.mpf("2.1")):
        return "near_zero"
    if z < mp.mpf("0.5"):
        return "reflection"
    return "general"


def _regime_for(func):
    if func in _BETA_BAL:
        return "balanced"
    if func in _F_VAL:
        return "validated"
    return "all"


def _load_contracts(path=None):
    """Load the regime-aware contract, keyed by (function, regime)."""
    import os
    if path is None:
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "accuracy_contracts.csv")
    contracts = {}
    with open(path, newline="") as f:
        for row in csv.DictReader(f):
            m = "rel" if row["metric"].strip().lower().startswith("rel") else "abs"
            thr = row["threshold"].strip()
            # A characterization-only regime carries no threshold, so it gets no
            # "<=" claim either. Emitting "abs<=" would read as a numerical
            # promise with the number accidentally omitted.
            claim = f"{m}<={thr}" if thr else "characterization"
            contracts[(row["function"], row["regime"])] = {
                "metric": m, "claim": claim}
    return contracts


_CONTRACTS = _load_contracts()



# ===========================================================================
# DISCRETE FAMILIES (Binomial, Poisson, Geometric, Negative Binomial,
# Hypergeometric, Discrete Uniform)
#   Self-contained so they can be generated independently of the continuous
#   families. CDF/survival go through the same regularized incomplete beta /
#   gamma the VBA kernels use, so large n and large mean are exercised. All six
#   families are validated-and-frozen under active contracts in
#   accuracy_contracts.csv; the strict accuracy gate evaluates them, so their
#   observed_vba values must be present and current in the grid.
# ===========================================================================
def _betacf(a, b, x):
    tiny = mp.mpf("1e-300"); qab = a + b; qap = a + 1; qam = a - 1
    c = mp.mpf(1); d = 1 - qab * x / qap
    if abs(d) < tiny: d = tiny
    d = 1 / d; h = d
    for m in range(1, 20000):
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1 + aa * d
        if abs(d) < tiny: d = tiny
        c = 1 + aa / c
        if abs(c) < tiny: c = tiny
        d = 1 / d; h *= d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1 + aa * d
        if abs(d) < tiny: d = tiny
        c = 1 + aa / c
        if abs(c) < tiny: c = tiny
        d = 1 / d; de = d * c; h *= de
        if abs(de - 1) < mp.mpf("1e-45"): break
    return h


def _ibeta(x, a, b):
    x, a, b = mp.mpf(x), mp.mpf(a), mp.mpf(b)
    if x <= 0: return mp.mpf(0)
    if x >= 1: return mp.mpf(1)
    lbt = mp.loggamma(a + b) - mp.loggamma(a) - mp.loggamma(b) + a * mp.log(x) + b * mp.log(1 - x)
    bt = mp.e ** lbt
    if x < (a + 1) / (a + b + 2): return bt * _betacf(a, b, x) / a
    return 1 - bt * _betacf(b, a, 1 - x) / b


def _binom_pmf(k, n, pr):
    k, n, pr = mp.mpf(k), mp.mpf(n), mp.mpf(pr)
    return mp.binomial(n, k) * pr ** k * (1 - pr) ** (n - k)


def _binom_logpmf(k, n, pr):
    k, n, pr = mp.mpf(k), mp.mpf(n), mp.mpf(pr)
    return mp.log(mp.binomial(n, k)) + k * mp.log(pr) + (n - k) * mp.log(1 - pr)


def _binom_cdf(k, n, pr):
    k, n, pr = mp.mpf(k), mp.mpf(n), mp.mpf(pr)
    if k >= n:
        return mp.mpf(1)
    return _ibeta(1 - pr, n - k, k + 1)


def _binom_sf(k, n, pr):
    k, n, pr = mp.mpf(k), mp.mpf(n), mp.mpf(pr)
    if k >= n:
        return mp.mpf(0)
    return _ibeta(pr, k + 1, n - k)


def _binom_inv(prob, n, pr):
    prob = mp.mpf(prob)
    lo, hi = -1, int(n)
    while hi - lo > 1:
        mid = (lo + hi) // 2
        if _binom_cdf(mid, n, pr) >= prob:
            hi = mid
        else:
            lo = mid
    return mp.mpf(hi)


def _pois_pmf(k, lam):
    k, lam = mp.mpf(k), mp.mpf(lam)
    return mp.e ** (k * mp.log(lam) - lam - mp.loggamma(k + 1))


def _pois_logpmf(k, lam):
    k, lam = mp.mpf(k), mp.mpf(lam)
    return k * mp.log(lam) - lam - mp.loggamma(k + 1)


def _pois_cdf(k, lam):
    return mp.gammainc(mp.mpf(k) + 1, mp.mpf(lam), mp.inf, regularized=True)


def _pois_sf(k, lam):
    return mp.gammainc(mp.mpf(k) + 1, 0, mp.mpf(lam), regularized=True)


def _pois_inv(prob, lam):
    prob = mp.mpf(prob)
    lo = -1
    hi = int(mp.floor(mp.mpf(lam) + 12 * mp.sqrt(mp.mpf(lam)) + 40))
    while hi - lo > 1:
        mid = (lo + hi) // 2
        if _pois_cdf(mid, lam) >= prob:
            hi = mid
        else:
            lo = mid
    return mp.mpf(hi)


def _geo_pmf(k, pr):
    k, pr = mp.mpf(k), mp.mpf(pr)
    return pr * (1 - pr) ** k


def _geo_logpmf(k, pr):
    k, pr = mp.mpf(k), mp.mpf(pr)
    return mp.log(pr) + k * mp.log(1 - pr)


def _geo_cdf(k, pr):
    k, pr = mp.mpf(k), mp.mpf(pr)
    return 1 - (1 - pr) ** (k + 1)


def _geo_sf(k, pr):
    k, pr = mp.mpf(k), mp.mpf(pr)
    return (1 - pr) ** (k + 1)


def _geo_inv(prob, pr):
    prob, pr = mp.mpf(prob), mp.mpf(pr)
    k = int(mp.ceil(mp.log(1 - prob) / mp.log(1 - pr) - 1))
    if k < 0:
        k = 0
    while k > 0 and _geo_cdf(k - 1, pr) >= prob:
        k -= 1
    while _geo_cdf(k, pr) < prob:
        k += 1
    return mp.mpf(k)



def _nb_pmf(k, r, pr):
    k, r, pr = mp.mpf(k), mp.mpf(r), mp.mpf(pr)
    return mp.binomial(k + r - 1, k) * pr ** r * (1 - pr) ** k


def _nb_logpmf(k, r, pr):
    k, r, pr = mp.mpf(k), mp.mpf(r), mp.mpf(pr)
    return mp.log(mp.binomial(k + r - 1, k)) + r * mp.log(pr) + k * mp.log(1 - pr)


def _nb_cdf(k, r, pr):
    return _ibeta(mp.mpf(pr), mp.mpf(r), mp.mpf(k) + 1)


def _nb_sf(k, r, pr):
    return _ibeta(1 - mp.mpf(pr), mp.mpf(k) + 1, mp.mpf(r))


def _nb_inv(prob, r, pr):
    prob = mp.mpf(prob)
    mean = float(r) * (1 - float(pr)) / float(pr)
    sd = mean ** 0.5 / float(pr) if pr < 1 else 1.0
    lo, hi = -1, int(mean + 40 * sd + 60)
    while hi - lo > 1:
        m = (lo + hi) // 2
        if _nb_cdf(m, r, pr) >= prob:
            hi = m
        else:
            lo = m
    return mp.mpf(hi)


def _hy_pmf(k, n, K, N):
    k, n, K, N = mp.mpf(k), mp.mpf(n), mp.mpf(K), mp.mpf(N)
    return mp.binomial(K, k) * mp.binomial(N - K, n - k) / mp.binomial(N, n)


def _hy_logpmf(k, n, K, N):
    k, n, K, N = mp.mpf(k), mp.mpf(n), mp.mpf(K), mp.mpf(N)
    return (mp.log(mp.binomial(K, k)) + mp.log(mp.binomial(N - K, n - k))
            - mp.log(mp.binomial(N, n)))


def _hy_cdf(k, n, K, N):
    lo = max(0, int(n) + int(K) - int(N))
    return sum((_hy_pmf(j, n, K, N) for j in range(lo, int(k) + 1)), mp.mpf(0))


def _hy_sf(k, n, K, N):
    hi = min(int(n), int(K))
    return sum((_hy_pmf(j, n, K, N) for j in range(int(k) + 1, hi + 1)), mp.mpf(0))


def _hy_inv(prob, n, K, N):
    prob = mp.mpf(prob)
    hi = min(int(n), int(K))
    cum = mp.mpf(0)
    for j in range(max(0, int(n) + int(K) - int(N)), hi + 1):
        cum += _hy_pmf(j, n, K, N)
        if cum >= prob:
            return mp.mpf(j)
    return mp.mpf(hi)



def _du_n(lo, hi):
    return mp.mpf(hi) - mp.mpf(lo) + 1


def _du_pmf(x, lo, hi):
    if x != int(x) or x < lo or x > hi:
        return mp.mpf(0)
    return mp.mpf(1) / _du_n(lo, hi)


def _du_logpmf(lo, hi):
    return -mp.log(_du_n(lo, hi))


def _du_cdf(x, lo, hi):
    if x < lo:
        return mp.mpf(0)
    if x >= hi:
        return mp.mpf(1)
    return (mp.floor(mp.mpf(x)) - lo + 1) / _du_n(lo, hi)


def _du_sf(x, lo, hi):
    if x < lo:
        return mp.mpf(1)
    if x >= hi:
        return mp.mpf(0)
    return (mp.mpf(hi) - mp.floor(mp.mpf(x))) / _du_n(lo, hi)


def _du_inv(prob, lo, hi):
    # least k in the support with CDF(k) >= prob
    return mp.mpf(lo) + mp.ceil(mp.mpf(prob) * _du_n(lo, hi)) - 1


def _du_mean(lo, hi):
    return (mp.mpf(lo) + mp.mpf(hi)) / 2


def _du_var(lo, hi):
    n = _du_n(lo, hi)
    return (n - 1) * (n + 1) / 12


def build_discrete_rows():
    rows = []
    REL12, REL9, REL14, ABS9 = "rel<=1E-12", "rel<=1E-9", "rel<=1E-14", "abs<=1E-9"

    def row(func, kernel, args, ref, claim, metric):
        rows.append({
            "function": func, "vba_kernel": kernel, "claim": claim, "metric": metric,
            "arg1": format_double_arg(args[0]) if len(args) > 0 else "",
            "arg2": format_double_arg(args[1]) if len(args) > 1 else "",
            "arg3": format_double_arg(args[2]) if len(args) > 2 else "",
            "arg4": format_double_arg(args[3]) if len(args) > 3 else "",
            "reference": mp.nstr(ref, 25), "observed_vba": "",
            "regime": "all", "evidence_set": "main grid",
        })

    for n in [mp.mpf(20), mp.mpf(1000), mp.mpf(100000), mp.mpf(1000000), mp.mpf(10000000)]:
        for pr in [mp.mpf("0.02"), mp.mpf("0.5"), mp.mpf("0.9")]:
            sd = mp.sqrt(n * pr * (1 - pr))
            kmid = mp.floor(n * pr)
            ktail = mp.floor(n * pr + 3 * sd)
            if ktail > n:
                ktail = n
            for k in sorted(set([mp.mpf(kmid), mp.mpf(ktail)])):
                row("Binomial_PMF", "K_STATS_Binomial_PMF", (k, n, pr), _binom_pmf(k, n, pr), REL12, "rel")
                row("Binomial_LogPMF", "K_STATS_Binomial_LogPMF", (k, n, pr), _binom_logpmf(k, n, pr), REL12, "rel")
                row("Binomial_Cumulative", "K_STATS_Binomial_Cumulative", (k, n, pr), _binom_cdf(k, n, pr), REL9, "rel")
                row("Binomial_Survival", "K_STATS_Binomial_Survival", (k, n, pr), _binom_sf(k, n, pr), REL9, "rel")
            for prob in [mp.mpf("0.05"), mp.mpf("0.5"), mp.mpf("0.975")]:
                row("Binomial_InverseCumulative", "K_STATS_Binomial_InverseCumulative", (prob, n, pr), _binom_inv(prob, n, pr), ABS9, "abs")
            # Canonicalise here: these references are inline expressions, not
            # helper calls, so the decorator never sees their parameters.
            nC, pC = D(n), D(pr)
            row("Binomial_Mean", "K_STATS_Binomial_Mean", (nC, pC), nC * pC, REL14, "rel")
            row("Binomial_Variance", "K_STATS_Binomial_Variance", (nC, pC), nC * pC * (1 - pC), REL14, "rel")
            row("Binomial_StdDev", "K_STATS_Binomial_StdDev", (nC, pC), mp.sqrt(nC * pC * (1 - pC)), REL14, "rel")

    for lam in [mp.mpf(3), mp.mpf(50), mp.mpf(1000), mp.mpf(1000000)]:
        sd = mp.sqrt(lam)
        for k in sorted(set([mp.mpf(mp.floor(lam)), mp.mpf(mp.floor(lam + 3 * sd))])):
            row("Poisson_PMF", "K_STATS_Poisson_PMF", (k, lam), _pois_pmf(k, lam), REL12, "rel")
            row("Poisson_LogPMF", "K_STATS_Poisson_LogPMF", (k, lam), _pois_logpmf(k, lam), REL12, "rel")
            row("Poisson_Cumulative", "K_STATS_Poisson_Cumulative", (k, lam), _pois_cdf(k, lam), REL9, "rel")
            row("Poisson_Survival", "K_STATS_Poisson_Survival", (k, lam), _pois_sf(k, lam), REL9, "rel")
        row("Poisson_LogPMF", "K_STATS_Poisson_LogPMF", (mp.mpf(0), lam), _pois_logpmf(0, lam), REL12, "rel")
        for prob in [mp.mpf("0.05"), mp.mpf("0.5"), mp.mpf("0.975")]:
            row("Poisson_InverseCumulative", "K_STATS_Poisson_InverseCumulative", (prob, lam), _pois_inv(prob, lam), ABS9, "abs")
        # Canonicalise here: these references are inline expressions, not
            # helper calls, so the decorator never sees their parameters.
        lamC = D(lam)
        row("Poisson_Mean", "K_STATS_Poisson_Mean", (lamC,), lamC, REL14, "rel")
        row("Poisson_Variance", "K_STATS_Poisson_Variance", (lamC,), lamC, REL14, "rel")
        row("Poisson_StdDev", "K_STATS_Poisson_StdDev", (lamC,), mp.sqrt(lamC), REL14, "rel")

    for pr in [mp.mpf("0.5"), mp.mpf("0.05"), mp.mpf("0.001"), mp.mpf("1e-6")]:
        mean = (1 - pr) / pr
        for k in sorted(set([mp.mpf(0), mp.mpf(mp.floor(mean)), mp.mpf(mp.floor(3 * mean + 5))])):
            row("Geometric_PMF", "K_STATS_Geometric_PMF", (k, pr), _geo_pmf(k, pr), REL12, "rel")
            row("Geometric_LogPMF", "K_STATS_Geometric_LogPMF", (k, pr), _geo_logpmf(k, pr), REL12, "rel")
            row("Geometric_Cumulative", "K_STATS_Geometric_Cumulative", (k, pr), _geo_cdf(k, pr), REL9, "rel")
            row("Geometric_Survival", "K_STATS_Geometric_Survival", (k, pr), _geo_sf(k, pr), REL9, "rel")
        for prob in [mp.mpf("0.05"), mp.mpf("0.5"), mp.mpf("0.975")]:
            row("Geometric_InverseCumulative", "K_STATS_Geometric_InverseCumulative", (prob, pr), _geo_inv(prob, pr), ABS9, "abs")
        # Canonicalise here: these references are inline expressions, not
            # helper calls, so the decorator never sees their parameters.
        pC = D(pr)
        row("Geometric_Mean", "K_STATS_Geometric_Mean", (pC,), (1 - pC) / pC, REL14, "rel")
        row("Geometric_Variance", "K_STATS_Geometric_Variance", (pC,), (1 - pC) / pC ** 2, REL14, "rel")
        row("Geometric_StdDev", "K_STATS_Geometric_StdDev", (pC,), mp.sqrt(1 - pC) / pC, REL14, "rel")

    # --- Negative Binomial (failures before r-th success; args k, r, p) ---
    for r in [mp.mpf(1), mp.mpf(5), mp.mpf(50), mp.mpf(500), mp.mpf(5000)]:
        for pr in [mp.mpf("0.2"), mp.mpf("0.5"), mp.mpf("0.85")]:
            mean = r * (1 - pr) / pr
            sd = mp.sqrt(r * (1 - pr)) / pr
            for k in sorted(set([mp.mpf(mp.floor(mean)), mp.mpf(mp.floor(mean + 3 * sd))])):
                row("NegativeBinomial_PMF", "K_STATS_NegativeBinomial_PMF", (k, r, pr), _nb_pmf(k, r, pr), REL12, "rel")
                row("NegativeBinomial_LogPMF", "K_STATS_NegativeBinomial_LogPMF", (k, r, pr), _nb_logpmf(k, r, pr), REL12, "rel")
                row("NegativeBinomial_Cumulative", "K_STATS_NegativeBinomial_Cumulative", (k, r, pr), _nb_cdf(k, r, pr), REL9, "rel")
                row("NegativeBinomial_Survival", "K_STATS_NegativeBinomial_Survival", (k, r, pr), _nb_sf(k, r, pr), REL9, "rel")
            for prob in [mp.mpf("0.07"), mp.mpf("0.53"), mp.mpf("0.94")]:
                row("NegativeBinomial_InverseCumulative", "K_STATS_NegativeBinomial_InverseCumulative", (prob, r, pr), _nb_inv(prob, r, pr), ABS9, "abs")
            # Canonicalise here: these references are inline expressions, not
            # helper calls, so the decorator never sees their parameters.
            rC, pC = D(r), D(pr)
            row("NegativeBinomial_Mean", "K_STATS_NegativeBinomial_Mean", (rC, pC), rC * (1 - pC) / pC, REL14, "rel")
            row("NegativeBinomial_Variance", "K_STATS_NegativeBinomial_Variance", (rC, pC), rC * (1 - pC) / pC ** 2, REL14, "rel")
            row("NegativeBinomial_StdDev", "K_STATS_NegativeBinomial_StdDev", (rC, pC), mp.sqrt(rC * (1 - pC)) / pC, REL14, "rel")

    # --- Hypergeometric (args k, n, K, N: sample succ, sample size, pop succ, pop size) ---
    for n, K, N in [(10, 20, 50), (30, 40, 100), (100, 500, 1000), (50, 200, 1000), (500, 5000, 100000)]:
        n, K, N = mp.mpf(n), mp.mpf(K), mp.mpf(N)
        lo = max(0, int(n) + int(K) - int(N)); hi = min(int(n), int(K))
        mode = int(mp.floor((n + 1) * (K + 1) / (N + 2)))
        sd = mp.sqrt(n * (K / N) * ((N - K) / N) * ((N - n) / (N - 1)))
        # PMF/LogPMF near the mode where the mass is representable (support
        # extremes for large N underflow far below double precision, where a
        # relative-error contract is meaningless).
        kset = sorted(set(max(lo, min(hi, mode + d)) for d in (0, int(mp.ceil(2 * sd)))))
        for k in [mp.mpf(x) for x in kset]:
            row("Hypergeometric_PMF", "K_STATS_Hypergeometric_PMF", (k, n, K, N), _hy_pmf(k, n, K, N), REL12, "rel")
            row("Hypergeometric_LogPMF", "K_STATS_Hypergeometric_LogPMF", (k, n, K, N), _hy_logpmf(k, n, K, N), REL12, "rel")
            row("Hypergeometric_Cumulative", "K_STATS_Hypergeometric_Cumulative", (k, n, K, N), _hy_cdf(k, n, K, N), REL9, "rel")
            row("Hypergeometric_Survival", "K_STATS_Hypergeometric_Survival", (k, n, K, N), _hy_sf(k, n, K, N), REL9, "rel")
        for prob in [mp.mpf("0.13"), mp.mpf("0.57"), mp.mpf("0.91")]:
            row("Hypergeometric_InverseCumulative", "K_STATS_Hypergeometric_InverseCumulative", (prob, n, K, N), _hy_inv(prob, n, K, N), ABS9, "abs")
        # Canonicalise here: these references are inline expressions, not
            # helper calls, so the decorator never sees their parameters.
        nC, KC, NC = D(n), D(K), D(N)
        row("Hypergeometric_Mean", "K_STATS_Hypergeometric_Mean", (nC, KC, NC), nC * KC / NC, REL14, "rel")
        row("Hypergeometric_Variance", "K_STATS_Hypergeometric_Variance", (nC, KC, NC), nC * (KC / NC) * ((NC - KC) / NC) * ((NC - nC) / (NC - 1)), REL14, "rel")
        row("Hypergeometric_StdDev", "K_STATS_Hypergeometric_StdDev", (nC, KC, NC), mp.sqrt(nC * (KC / NC) * ((NC - KC) / NC) * ((NC - nC) / (NC - 1))), REL14, "rel")

    # --- Discrete Uniform (inclusive integer support [Lower, Upper]) ---
    # Supports deliberately include a negative range (exercises floor vs
    # truncate-toward-zero), the degenerate single-point support, and large
    # supports with non-round cardinality.
    #
    # Two grid-design rules keep every row a meaningful accuracy claim:
    #   * inverse probabilities are built as (j + 0.37) / n, so prob * n never
    #     lands on an integer - a discrete quantile evaluated exactly on a CDF
    #     step is ill-conditioned and would not be a real claim;
    #   * rows whose reference is exactly zero are skipped for the relative
    #     metric (a relative error against zero is vacuous). The degenerate
    #     n = 1 support is still covered through its non-zero rows, and the
    #     zero-valued cases are asserted exactly in the VBA test suite.
    for lo, hi in [(1, 6), (0, 9), (-5, 6), (1, 1), (-999983, 1000000), (0, 999983)]:
        lo_m, hi_m = mp.mpf(lo), mp.mpf(hi)
        n = _du_n(lo_m, hi_m)

        def du_row(fn, args, ref, claim, metric):
            if metric == "rel" and ref == 0:
                return
            row(fn, "K_STATS_" + fn, args, ref, claim, metric)

        for x in [mp.mpf(v) for v in sorted(set([lo, (lo + hi) // 2, hi]))]:
            du_row("DiscreteUniform_PMF", (x, lo_m, hi_m), _du_pmf(x, lo_m, hi_m), REL14, "rel")
            du_row("DiscreteUniform_LogPMF", (x, lo_m, hi_m), _du_logpmf(lo_m, hi_m), REL14, "rel")
            du_row("DiscreteUniform_Cumulative", (x, lo_m, hi_m), _du_cdf(x, lo_m, hi_m), REL14, "rel")
            if x < hi_m:
                du_row("DiscreteUniform_Survival", (x, lo_m, hi_m), _du_sf(x, lo_m, hi_m), REL14, "rel")

        for j in sorted(set([0, int(n) // 3, int(n) - 1])):
            # A design point: formed in binary64, as the committed rows were,
            # so the generator names the Doubles the grid holds (#349).
            prob = mp.mpf((j + 0.37) / int(n))
            du_row("DiscreteUniform_InverseCumulative", (prob, lo_m, hi_m), _du_inv(prob, lo_m, hi_m), ABS9, "abs")

        du_row("DiscreteUniform_Mean", (lo_m, hi_m), _du_mean(lo_m, hi_m), REL14, "rel")
        du_row("DiscreteUniform_Variance", (lo_m, hi_m), _du_var(lo_m, hi_m), REL14, "rel")
        du_row("DiscreteUniform_StdDev", (lo_m, hi_m), mp.sqrt(_du_var(D(lo_m), D(hi_m))), REL14, "rel")

    return rows



# ===========================================================================
# DEEP-TAIL INVERSE NORMAL (regime "deep_tail")
#   The central inverse contracts are tight but domain-restricted: beyond the
#   former PROB_CDF_SPLIT transition (q near 1E-12, z near 7.03; the constant
#   left the source with #72) the achievable RELATIVE accuracy is bounded by
#   the relative accuracy of the normal CDF in its tail. These rows measure
#   what the kernels actually deliver where the README advertises them
#   (K_STATS_NormalStandard_InverseSurvival(1E-18) and beyond), so the claim is
#   evidence rather than a disclaimer.
# ===========================================================================
def _dt_Q(z):
    return mp.mpf("0.5") * mp.erfc(mp.mpf(z) / mp.sqrt(2))


def _dt_inv_surv(q):
    """z such that Q(z) = q.

    Newton in log space at extra working precision, seeded with the standard
    tail asymptote. A plain root-find loses conditioning once q is tiny, so the
    result is round-trip verified before it is allowed into the grid.
    """
    q = mp.mpf(q)
    with mp.workdps(mp.mp.dps + 30):
        t = mp.sqrt(-2 * mp.log(q))
        z = t - (mp.log(t) + mp.log(2 * mp.pi) / 2) / t
        if z <= 0:
            z = mp.mpf("0.5")
        for _ in range(200):
            step = (mp.log(_dt_Q(z)) - mp.log(q)) / (-mp.npdf(z) / _dt_Q(z))
            z = z - step
            if abs(step) < mp.mpf(10) ** (-(mp.mp.dps - 5)):
                break
        rel = abs(_dt_Q(z) - q) / q
    # Self-check: a reference that does not round-trip must never reach the grid.
    if rel > mp.mpf("1e-40"):
        raise SystemExit(f"deep-tail reference failed round-trip at q={q}: rel={rel}")
    return +z


def build_deep_tail_rows():
    rows = []
    REL = "measured"

    def row(func, args, ref):
        # The deep_tail contracts hold q <= 1E-13. The first probe, q = 1E-12,
        # sits on the other side of the former PROB_CDF_SPLIT transition and is
        # committed under split_boundary (#349).
        regime = "deep_tail" if args[0] <= mp.mpf("1e-13") else "split_boundary"
        rows.append({
            "function": func, "vba_kernel": "K_STATS_" + func,
            "claim": REL, "metric": "rel",
            "arg1": format_double_arg(args[0]) if len(args) > 0 else "",
            "arg2": format_double_arg(args[1]) if len(args) > 1 else "",
            "arg3": format_double_arg(args[2]) if len(args) > 2 else "",
            "arg4": "",
            "reference": mp.nstr(ref, 25), "observed_vba": "",
            "regime": regime, "evidence_set": "main grid",
        })

    probs = ["1e-12", "1e-15", "1e-18", "1e-30", "1e-50", "1e-100", "1e-200", "1e-300"]
    for qs in probs:
        q = mp.mpf(qs)
        z = _dt_inv_surv(q)
        row("NormalStandard_InverseSurvival", (q,), z)
        # left tail: Phi(z) = p  =>  z = -InverseSurvival(p)
        row("NormalStandard_InverseCumulative", (q,), -z)
        for mean, sd in [(mp.mpf(100), mp.mpf(15)), (mp.mpf("-2.5"), mp.mpf("0.75"))]:
            row("Normal_InverseSurvival", (q, mean, sd), mean + sd * z)
        for ml, sl in [(mp.mpf(0), mp.mpf(1)), (mp.mpf(1), mp.mpf("0.5"))]:
            row("Lognormal_InverseSurvival", (q, ml, sl), mp.e ** (ml + sl * z))

    return rows


# Probabilities of #629, as the Doubles the exporter passes.
_NORMAL_INV_MEDIAN = [mp.mpf(v) for v in (
    0.499999999, 0.500000001, 0.500001, 0.4999, 0.5003, 0.49, 0.51, 0.3, 0.7)]
_NORMAL_INV_NEAR_ONE = [(mp.mpf(v), regime) for v, regime in (
    (0.999999999999, "split_boundary"),         # 1 - 1E-12
    (0.9999999999999254, "deep_tail"),          # the worst point measured
    (0.99999999999999, "deep_tail"),            # 1 - 1E-14
    (0.9999999999999999, "deep_tail"))]         # the largest Double below 1


# Balanced Beta tails of #626, as the Doubles the exporter passes: next to the
# change of orientation of the continued fraction, at the largest Double below
# one, and below the range of the pair logarithm. The 30 further points of the
# issue are read from beta_fraction_study/regression_cases.json.
_BETA_626 = (
    ("Beta_Survival", 0.16230268996005714, 12834.544768291387, 66254.12196425539),
    ("Beta_Cumulative", 0.16230268996005714, 12834.544768291387, 66254.12196425539),
    ("Beta_Survival", 0.3820448870966016, 33838.79689125944, 55819.978481740545),
    ("Beta_Cumulative", 0.8727732189982099, 78907.67581707962, 11208.044405353097),
    ("Beta_Survival", 0.10737504133764049, 10255.645455483831, 85264.09230019702),
    ("Beta_Cumulative", 0.12204755904881903, 12204.0, 87795.99999999999),
    ("Beta_Cumulative", 0.12204755904881905, 12204.0, 87795.99999999999),
    ("Beta_Survival", 0.12204755904881903, 12204.0, 87795.99999999999),
    ("Beta_Survival", 0.12204755904881905, 12204.0, 87795.99999999999),
    ("Beta_Survival", 0.9999999999999999, 39.7683424382, 18.695954),
    ("Beta_Survival", 0.9999999999999999, 60.0, 20.0),
    ("Beta_Survival", 0.9999999999999999, 60.0, 19.0),
    ("Beta_Survival", 0.9999999999999999, 60.44280576410725, 16.361555280575804),
    ("Beta_Survival", 0.9999999999999991, 60.0, 20.0),
    ("Beta_Cumulative", 1e-134, 1.9542237997443874, 2.91620488876556),
    ("Beta_Cumulative", 1e-250, 1.1, 0.75),
    ("Beta_Cumulative", 1e-102, 2.75, 9.5))


# StudentT_Cumulative next to |t| = 1.732, where its incomplete beta changes
# orientation (#631): up to 1.1E-11 by the port of the source before #626.
_STUDENT_T_631 = (
    (-1.732029411431076, 80950.063422738),
    (-1.7320323265818762, 93719.1883903235),
    (-1.7319064880411268, 12000.0),
)


def _beta_626_points():
    """(function, x, a, b) of every point of #626."""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "beta_fraction_study",
                        "regression_cases.json")
    with open(path, encoding="utf-8") as f:
        triples = json.load(f)["triples"]
    return _BETA_626 + tuple((t["function"], float(c["x"]), float(t["A"]), float(t["B"]))
                             for t in triples for c in t["cases"])


# Quantiles solved at the exact binary64 arguments. The constants written here
# before #349 were solved at the decimal spellings and missed the committed
# references by up to 2.2E-13 relative; a 90-digit check puts the committed
# values within 2E-25 of the root in probability, and the earlier ones 6E-17.
_TU_BETA_INV = [
    (0.020391305237761687, 0.5, 0.05, '0.0460103189252829776817163'),
    (0.011614828246796624, 0.2, 0.01, '0.0008504300838312332800788581'),
    (0.023229656493593247, 0.2, 0.01, '0.02663371583762862828433306'),
    (0.09081818114602173, 0.0001, 1e-05, '0.00004516721985176109752297216'),
    (0.09090818114535563, 0.0001, 1e-05, '0.47501885401617214363346'),
    # Quantiles near an end at small shape sums, where the fraction of the far
    # tail settles slowly or not at all (#518)
    (0.75, 0.001, 0.1, '2.07031269503873440879572158485767554790775e-121'),
    (0.62, 0.02, 0.1, '0.000000325764079817821713781807091818790266158702'),
    (0.7, 0.03, 0.2, '0.000545665136021287264548610832080912637169253'),
    (0.3, 0.2, 0.03, '0.999454334863978711293657986927465234723525'),
]
_TU_F_INV = [
    (0.04183587875236068, 1.0, 0.1, '0.02146355524527151551756332'),
    (0.08367175750472136, 1.0, 0.1, '0.1067565108965985188060758'),
    (0.15060916350849846, 1.0, 0.1, '0.6549861983264713460869071'),
    (0.16717617149443328, 1.0, 0.1, '0.9957837553502973832462148'),
    (0.018292907737209336, 0.4, 0.02, '0.0004129422049921149347088256'),
    (0.03658581547441867, 0.4, 0.02, '0.01379719153186172187404898'),
    (0.06585446785395362, 0.4, 0.02, '0.4500007034584452245028831'),
    (0.07309845931788851, 0.4, 0.02, '0.9920563872998486594073559'),
    (0.09083909184035142, 0.0002, 2e-05, '0.00004515249603703414461200275'),
]


# ===========================================================================
# TINY / TINY UNBALANCED SHAPES  (regimes "tiny_unbalanced" and
# "tiny_unbalanced_representable")
#
#   PROB_LogBeta dispatched to PROB_LogGammaDelta on the ratio alone, without
#   the kernel's documented LargeArg >= 1 precondition. With both shapes far
#   below one that route left its validated Lanczos regime (measured ~2E-6
#   absolute at 1E-12, ~9E-3 at 1E-16) while the literal three-log-gamma
#   identity stays well conditioned there. These rows are the evidence for the
#   corrected dispatch, and they cover the downstream Beta and F surfaces that
#   consume Log(Beta) - including F, whose density calls
#   PROB_LogBeta(DF1 / 2, DF2 / 2) and so reaches the same path.
#
#   The inverse is deliberately NOT covered at genuinely tiny shapes: the
#   distribution collapses to a two-point limit whose interior CDF plateau is
#   ~b/(a+b), so the mathematical quantile leaves the representable Double
#   range. See BetaInverse.InteriorQuantileRepresentability.
# ===========================================================================
def _tu_logbeta(a, b):
    return mp.loggamma(mp.mpf(a)) + mp.loggamma(mp.mpf(b)) - mp.loggamma(mp.mpf(a) + mp.mpf(b))


def _tu_beta_density(x, a, b):
    x, a, b = mp.mpf(x), mp.mpf(a), mp.mpf(b)
    return mp.e ** ((a - 1) * mp.log(x) + (b - 1) * mp.log(1 - x) - _tu_logbeta(a, b))


def _tu_beta_cdf(x, a, b):
    return mp.betainc(mp.mpf(a), mp.mpf(b), 0, mp.mpf(x), regularized=True)


def _tu_f_density(x, d1, d2):
    x, d1, d2 = mp.mpf(x), mp.mpf(d1), mp.mpf(d2)
    return mp.e ** ((d1 / 2) * mp.log(d1 / d2) + (d1 / 2 - 1) * mp.log(x)
                    - ((d1 + d2) / 2) * mp.log(1 + d1 * x / d2) - _tu_logbeta(d1 / 2, d2 / 2))


def _tu_f_cdf(x, d1, d2):
    x, d1, d2 = mp.mpf(x), mp.mpf(d1), mp.mpf(d2)
    return mp.betainc(d1 / 2, d2 / 2, 0, d1 * x / (d1 * x + d2), regularized=True)


# Survival as a direct upper tail (#159), never 1 - CDF: I_{1-x}(b, a) for Beta
# and I_{d2/(d1 x + d2)}(d2/2, d1/2) for F, with 1 - y formed without a
# subtraction.
def _tu_beta_sf(x, a, b):
    x, a, b = mp.mpf(x), mp.mpf(a), mp.mpf(b)
    return mp.betainc(b, a, 0, 1 - x, regularized=True)


def _tu_f_sf(x, d1, d2):
    x, d1, d2 = mp.mpf(x), mp.mpf(d1), mp.mpf(d2)
    return mp.betainc(d2 / 2, d1 / 2, 0, d2 / (d1 * x + d2), regularized=True)


def build_tiny_unbalanced_rows():
    rows = []
    LOGABS, REL = "abs<=2E-13", "rel<=1E-12"

    def row(func, args, ref, claim, metric, regime):
        # Self-check: a reference that is not representable must never enter the
        # grid as a value claim.
        v = float(ref)
        if metric == "rel" and (v == 0.0 or not (abs(v) > 1e-300)):
            return
        rows.append({
            "function": func, "vba_kernel": func if func.startswith("PROB_") else "K_STATS_" + func,
            "claim": claim, "metric": metric,
            "arg1": format_double_arg(args[0]), "arg2": format_double_arg(args[1]),
            "arg3": format_double_arg(args[2]) if len(args) > 2 else "", "arg4": "",
            "reference": mp.nstr(ref, 25), "observed_vba": "",
            "regime": regime, "evidence_set": "main grid",
        })

    # --- PROB_LogBeta: tiny/tiny, symmetric order, both sides of the 0.1 ratio ---
    pairs = [(1e-12, 9.9e-14), (9.9e-14, 1e-12), (1e-16, 9.9e-18), (9.9e-18, 1e-16),
             (1e-8, 1e-9), (1e-4, 1e-5), (1e-6, 1.1e-7), (1e-6, 1.5e-7),
             (1e-3, 9.9e-5), (1e-3, 1.1e-4)]
    for a, b in pairs:
        row("PROB_LogBeta", (mp.mpf(a), mp.mpf(b)), _tu_logbeta(a, b), LOGABS, "abs", "tiny_unbalanced")

    # --- Beta forward surface at those shapes ---
    for a, b in [(1e-12, 9.9e-14), (1e-16, 9.9e-18), (1e-8, 1e-9), (1e-4, 1e-5), (1e-3, 9.9e-5)]:
        for x in [mp.mpf("0.25"), mp.mpf("0.5"), mp.mpf("0.75")]:
            row("Beta_Density", (x, mp.mpf(a), mp.mpf(b)), _tu_beta_density(x, a, b), REL, "rel", "tiny_unbalanced")
            c = _tu_beta_cdf(x, a, b)
            row("Beta_Cumulative", (x, mp.mpf(a), mp.mpf(b)), c, REL, "rel", "tiny_unbalanced")
            row("Beta_Survival", (x, mp.mpf(a), mp.mpf(b)), _tu_beta_sf(x, a, b), REL, "rel",
                "tiny_unbalanced")

    # --- F forward surface; x straddles the log-ratio branch at x = DF2 / DF1 ---
    for d1, d2 in [(2e-12, 1.98e-13), (1.98e-13, 2e-12), (2e-16, 1.98e-17),
                   (2e-8, 2e-9), (2e-4, 2e-5)]:
        # Design points formed in binary64, as the committed rows were (#349):
        # a 50-digit quotient rounds to a neighbouring Double for 4 of the 15.
        branch = d2 / d1
        for x in [mp.mpf(branch / 10), mp.mpf(branch), mp.mpf(branch * 10)]:
            row("F_Density", (x, mp.mpf(d1), mp.mpf(d2)), _tu_f_density(x, d1, d2), REL, "rel", "tiny_unbalanced")
            c = _tu_f_cdf(x, d1, d2)
            row("F_Cumulative", (x, mp.mpf(d1), mp.mpf(d2)), c, REL, "rel", "tiny_unbalanced")
            # The survival reference is taken at the Double the exporter passes
            # (#159): x = branch * k is not representable in general.
            row("F_Survival", (x, mp.mpf(d1), mp.mpf(d2)), _tu_f_sf(mp.mpf(float(x)), d1, d2), REL, "rel",
                "tiny_unbalanced")

    # --- Inverses: ONLY where the quantile stays representable ---
    for pr, a, b, q in _TU_BETA_INV:
        row("Beta_InverseCumulative", (mp.mpf(pr), mp.mpf(a), mp.mpf(b)), mp.mpf(q),
            "tail_rel<=1E-9", "rel", "tiny_unbalanced_representable")
    for pr, d1, d2, q in _TU_F_INV:
        row("F_InverseCumulative", (mp.mpf(pr), mp.mpf(d1), mp.mpf(d2)), mp.mpf(q),
            "tail_rel<=1E-9", "rel", "tiny_unbalanced_representable")

    return rows


# ===========================================================================
# POSITIVE RATIO  (regimes "positive_ratio_subnormal" and
# "positive_ratio_hard_underflow", #13)
#
#   A positive X whose standardized argument, X / ScaleParam or X / 2, is
#   stored as zero or as a subnormal. The reference is taken at the exact
#   ratio of the two Doubles the exporter passes, never at the stored one:
#   the gap between them is what the recovery repairs.
#
#   Gamma rows use two normal operands, the form in which the defect is
#   reached from ordinary inputs. Chi-square can only reach it from a
#   subnormal X, so those tokens are subnormal decimals; a mis-parsed token
#   with few significant bits moves the result far beyond the threshold and
#   fails the contract, so it cannot pass unnoticed.
#
#   Rows whose reference is not a normal Double are not emitted.
def build_positive_ratio_rows():
    rows = []
    sub, hard = "positive_ratio_subnormal", "positive_ratio_hard_underflow"

    def row(func, args, ref, regime):
        v = abs(ref)
        if not (mp.mpf("1e-300") < v < mp.mpf("1e300")):
            return
        rows.append({
            "function": func, "vba_kernel": "K_STATS_" + func,
            "claim": _CONTRACTS[(func, regime)]["claim"], "metric": "rel",
            "arg1": format_double_arg(args[0]), "arg2": format_double_arg(args[1]),
            "arg3": format_double_arg(args[2]) if len(args) > 2 else "", "arg4": "",
            "reference": mp.nstr(ref, 25), "observed_vba": "",
            "regime": regime, "evidence_set": "main grid",
        })

    def lower(a, z):
        return mp.gammainc(a, 0, z, regularized=True)

    def upper(a, z):
        return mp.gammainc(a, z, mp.inf, regularized=True)

    def density(a, z, scale):
        return mp.e ** ((a - 1) * mp.log(z) - z - mp.loggamma(a)) / scale

    # --- Gamma: (X, Shape, ScaleParam). The ratios are 1E-400 (stored as
    # zero), and 1E-310 down to 5E-321 (subnormals of 45 to 10 bits).
    gamma_points = [("1e-300", "1e-4", "1e100"), ("1e-300", "0.5", "1e100"),
                    ("1e-250", "0.25", "1e150"), ("1e-200", "0.5", "1e110"),
                    ("1e-200", "0.9", "1e115"), ("3e-180", "0.3", "7e135"),
                    ("1e-150", "0.75", "2e170")]
    for xs, ks, ss in gamma_points:
        x, k, s = D(mp.mpf(xs)), D(mp.mpf(ks)), D(mp.mpf(ss))
        z = x / s
        row("Gamma_Density", (x, k, s), density(k, z, s), sub)
        row("Gamma_Cumulative", (x, k, s), lower(k, z), sub)
    for xs, ks, ss in [("1e-300", "1e-4", "1e100"), ("1e-300", "1e-6", "1e100"),
                       ("1e-250", "2.5e-3", "1e150"), ("1e-300", "1e-2", "1e100"),
                       ("1e-300", "0.5", "1e100")]:
        x, k, s = D(mp.mpf(xs)), D(mp.mpf(ks)), D(mp.mpf(ss))
        row("Gamma_Survival", (x, k, s), upper(k, x / s), hard)

    # --- Chi-square: (X, DegreesFreedom). X is the smallest positive Double
    # (its half is stored as zero) or a subnormal of 45, 28, 22 or 11 bits.
    minsub = mp.mpf(2) ** -1074
    for xs in [None, "1e-310", "1e-315", "3e-317", "1e-320"]:
        x = minsub if xs is None else D(mp.mpf(xs))
        for dfs in ["0.0002", "0.5", "1", "1.99"]:
            df = D(mp.mpf(dfs))
            row("ChiSquare_Density", (x, df), density(df / 2, x / 2, mp.mpf(2)), sub)
            row("ChiSquare_Cumulative", (x, df), lower(df / 2, x / 2), sub)
    for dfs in ["0.0002", "0.000002", "0.02", "0.5", "1"]:
        df = D(mp.mpf(dfs))
        row("ChiSquare_Survival", (minsub, df), upper(df / 2, minsub / 2), hard)

    return rows


# ===========================================================================
# GAMMA INVERSE AT THE FINAL SCALE  (regime
# "scaled_quantile_from_underflowed_unit", #14)
#
#   The unit-scale quantile is below the smallest normal Double and the final
#   quantile is an ordinary number: a scale from 1E100 up for Gamma, and for
#   Chi-square a half-quantile in [2^-1023, 2^-1022). The quantile is tiny, so
#   the lower series P = x^a e^-x / Gamma(a + 1) * (1 + x / (a + 1) + ...) is
#   inverted by fixed-point iteration from its leading term.
# ===========================================================================
def build_gamma_inverse_scale_rows():
    rows = []
    regime = "scaled_quantile_from_underflowed_unit"
    min_normal = mp.mpf(2) ** -1022

    def unit_quantile(p, a):
        log0 = (mp.log(p) + mp.loggamma(1 + a)) / a

        def refine(x):
            series = 1 + x / (a + 1) + x * x / ((a + 1) * (a + 2))
            return mp.e ** (log0 + (x - mp.log(series)) / a)

        # Four steps from the leading term; each gains the size of x in digits.
        return refine(refine(refine(refine(mp.e ** log0))))

    def row(func, args, unit, factor):
        ref = unit * factor
        assert unit < min_normal <= ref < mp.mpf("1e300"), (func, args)
        rows.append({
            "function": func, "vba_kernel": "K_STATS_" + func,
            "claim": _CONTRACTS[(func, regime)]["claim"], "metric": "rel",
            "arg1": format_double_arg(args[0]), "arg2": format_double_arg(args[1]),
            "arg3": format_double_arg(args[2]) if len(args) > 2 else "", "arg4": "",
            "reference": mp.nstr(ref, 25), "observed_vba": "",
            "regime": regime, "evidence_set": "main grid",
        })

    # --- Gamma: (Probability, Shape, ScaleParam)
    for ps, ks, ss in [("1e-5", "0.01", "1e250"), ("0.01", "0.005", "1e300"),
                       ("0.5", "0.0008", "1e280"), ("0.9", "0.0001", "1e200"),
                       ("1e-200", "0.5", "1e150"), ("1e-290", "0.9", "1e100"),
                       ("3e-7", "0.02", "7e305"), ("0.25", "0.001", "2e305")]:
        p, k, s = D(mp.mpf(ps)), D(mp.mpf(ks)), D(mp.mpf(ss))
        row("Gamma_InverseCumulative", (p, k, s), unit_quantile(p, k), s)

    # --- Chi-square: (Probability, DegreesFreedom); the final factor is 2
    for ps, dfs in [("0.4926168", "0.002"), ("4.150441e-16", "0.1"),
                    ("1.313012e-77", "0.5"), ("1.375595e-154", "1"),
                    ("6.357288e-247", "1.6")]:
        p, df = D(mp.mpf(ps)), D(mp.mpf(dfs))
        row("ChiSquare_InverseCumulative", (p, df), unit_quantile(p, df / 2), mp.mpf(2))

    return rows


# ===========================================================================
# ENVELOPE DOMAIN  (regime "envelope_domain", #159)
#
#   The main grid has carried these cumulative and survival rows since the
#   envelope_probe study opened the large-df domain, but no generator emitted
#   them (grid_reconciliation.csv: GRID_ONLY_UNEXPLAINED), and their survival
#   references were 1 minus a 30-digit cumulative, good to 11.5-23.7 digits.
#   They are generated here at the exact binary64 arguments, each survival a
#   direct upper tail:
#
#     ChiSquare  df 1E6, 1E7, 1E8; x = df + z sqrt(2 df), z = -1, 0, +1
#     StudentT   df 1E6, 1E7, 1E8; t = 0.5, 1, 2
#     F          (d1, d2) = (1E6, 1E6), (1E8, 1E8); f = 0.999, 1, 1.001
#
#   Both F shapes are large there, so the F references use the single-sourced
#   continued fraction of benchmark/_ibeta.py on the side where it converges,
#   rather than mpmath's hypergeometric betainc. The envelope_domain inverse
#   rows are not generated: they are not survival references, and solving them
#   at these df costs minutes per row.
# ===========================================================================
from _ibeta import f_cdf as _cf_f_cdf, f_sf as _cf_f_sf  # noqa: E402
from _ibeta import ibeta as _cf_ibeta, ibeta_upper as _cf_ibeta_upper  # noqa: E402

_ENV_CHI_DF = [1e6, 1e7, 1e8]
_ENV_T_DF = [1e6, 1e7, 1e8]
_ENV_T_X = ["0.5", "1.0", "2.0"]
_ENV_F_DF = [(1e6, 1e6), (1e8, 1e8)]
_ENV_F_X = ["0.999", "1.0", "1.001"]


def _env_chi_pq(x, df):
    """(P, Q) of Chi-square(df) at x: the ascending series below a + 1 and the
    Lentz continued fraction above, each giving its own tail directly. mpmath's
    lower gammainc does not converge at these shapes, and its upper one is the
    route the #159 survival audit uses, so this generator takes another."""
    a, z = mp.mpf(df) / 2, mp.mpf(x) / 2
    eps = mp.mpf(10) ** -(mp.mp.dps - 5)
    front = mp.e ** (-z + a * mp.log(z) - mp.loggamma(a))
    if z < a + 1:
        ap, term = a, 1 / a
        total = term
        while abs(term) > abs(total) * eps:
            ap += 1
            term *= z / ap
            total += term
        p = total * front
        return p, 1 - p
    tiny = mp.mpf(10) ** -(3 * mp.mp.dps)
    b = z + 1 - a; c = 1 / tiny; d = 1 / b; h = d
    i = 0
    while True:
        i += 1
        an = -i * (i - a)
        b += 2
        d = an * d + b
        d = tiny if abs(d) < tiny else d
        c = b + an / c
        c = tiny if abs(c) < tiny else c
        d = 1 / d
        h *= d * c
        if abs(d * c - 1) <= eps:
            break
    q = h * front
    return 1 - q, q


def _env_chi_cdf(x, df):
    return _env_chi_pq(x, df)[0]


def _env_chi_sf(x, df):
    return _env_chi_pq(x, df)[1]


def _env_f_cdf(x, d1, d2):
    return _cf_f_cdf(x, d1, d2)


def _env_f_sf(x, d1, d2):
    return _cf_f_sf(x, d1, d2)


def build_rows():
    rows = []

    def add(func, vba_kernel, args, ref, claim=None, metric=None, regime=None,
            pending_contract=False):
        # Claim and metric come from the single source of truth,
        # benchmark/accuracy_contracts.csv, so grid, summary, and README cannot drift.
        #
        # `regime` may be given explicitly. _regime_for() classifies by FUNCTION,
        # which most functions genuinely are - Beta balanced, F validated - but
        # LogGamma's regimes are argument-dependent: the same function is
        # small_positive below 0.25, near_zero around the zeros of Log(Gamma) at
        # 1 and 2, and general elsewhere. Putting that logic inside the generic
        # classifier would mean teaching it to inspect arbitrary argument tuples;
        # making it explicit at the call site keeps the exception visible.
        explicit_regime = regime is not None
        if regime is None:
            regime = _regime_for(func)
        if claim is None:
            # The (func, "all") fallback exists for functions whose contract is
            # function-wide. It must NOT apply when a regime was named
            # explicitly: an explicit regime means "this contract", and falling
            # back would stamp the new LogGamma regime rows with the claim of
            # LogGamma.all.output - the global relative claim that #15 exists to
            # retire, because relative error is ill-conditioned near the zeros.
            contract = _CONTRACTS.get((func, regime))
            if contract is None and not explicit_regime:
                contract = _CONTRACTS.get((func, "all"))
            if contract is None:
                # A missing contract is normally a bug: it means a row is being
                # generated for a claim nobody has written down. Silently
                # accepting one would let the next forgotten contract emit
                # blank-metadata rows unnoticed, so it must be requested.
                #
                # pending_contract=True is the narrow exception for evidence
                # promoted BEFORE its threshold is frozen - the threshold cannot
                # be derived until the promoted rows have been observed. A
                # --patch-metadata pass fills claim/metric once the contract
                # exists, and no committed grid may retain a blank-metadata row.
                if not pending_contract:
                    raise KeyError(
                        f"no contract for ({func!r}, {regime!r}); pass "
                        f"pending_contract=True only for evidence promoted "
                        f"ahead of its threshold")
                claim, metric = "", ""
            else:
                claim = contract["claim"]
                metric = contract["metric"]
        rows.append(
            {
                "function": func,
                "vba_kernel": vba_kernel,
                "claim": claim,
                "metric": metric,
                "arg1": format_double_arg(args[0]) if len(args) > 0 else "",
                "arg2": format_double_arg(args[1]) if len(args) > 1 else "",
                "arg3": format_double_arg(args[2]) if len(args) > 2 else "",
                "arg4": format_double_arg(args[3]) if len(args) > 3 else "",
                "reference": mp.nstr(ref, 25),
                "observed_vba": "",
                "regime": regime,
                "evidence_set": "main grid",
            }
        )

    # --- PROB_LogGamma ---
    # The legacy block emitted 40 rows over logspace(1E-8, 1E+50) under the
    # global claim LogGamma.all.output, rel < 6.1E-14. That contract is retired:
    # Log(Gamma(Z)) is zero at Z = 1 and Z = 2, so a single global RELATIVE
    # claim is ill-conditioned by construction, and the reflection path it was
    # measured against was separately defective for subnormal Z. Its evidence is
    # replaced by the three regime contracts emitted below, whose points come
    # from loggamma_regimes_study. The block and its 40 rows left the generator
    # and the grid together (#15).

    # --- PROB_LogGammaHalfDiff : Z > 0, rel <= 2E-14 (tested range) ---
    for z in logspace("1e-6", "1e12", 30):
        add("LogGammaHalfDiff", "PROB_LogGammaHalfDiff", (z,), _loggamma_halfdiff(z))

    # --- PROB_StirlingError : N >= 0.5, abs contract per accuracy_contracts.csv (include N=501 hot spot) ---
    ns = [mp.mpf("0.5"), mp.mpf(1), mp.mpf(2), mp.mpf(3), mp.mpf(5), mp.mpf(10),
          mp.mpf(50), mp.mpf(100), mp.mpf(500), mp.mpf(501), mp.mpf(1000), mp.mpf(1e6)]
    for n in ns:
        add("StirlingError", "PROB_StirlingError", (n,), _stirling_error(n))

    # --- PROB_LogChoose : N in [2, 2^53], all K, rel <= 3.2E-16 ---
    for n in [mp.mpf(2), mp.mpf(10), mp.mpf(100), mp.mpf(1030), mp.mpf(1e6), mp.mpf(2) ** 53]:
        # Deduplicate: at small n the fractions collide under floor. n=2 gives
        # k = 0,0,1,1,2 and n=10 gives 0,0,5,9,10, so three rows were emitted
        # twice and weighted twice by the gate. Sorting keeps the emission
        # order stable so the fix does not reorder the grid.
        for k in sorted({int(mp.floor(n * frac))
                         for frac in [mp.mpf("0.0"), mp.mpf("0.01"),
                                      mp.mpf("0.5"), mp.mpf("0.99"),
                                      mp.mpf("1.0")]}):
            add("LogChoose", "PROB_LogChoose", (n, mp.mpf(k)),
                _logchoose(n, mp.mpf(k)))

    # --- Student t ---
    for df in [mp.mpf(1), mp.mpf(2), mp.mpf(5), mp.mpf(30), mp.mpf(1000)]:
        for x in [mp.mpf("0.1"), mp.mpf(1), mp.mpf(2), mp.mpf(5), mp.mpf(20)]:
            add("StudentT_Density", "K_STATS_StudentT_Density", (x, df), _student_t_pdf(x, df))
            add("StudentT_Cumulative", "K_STATS_StudentT_Cumulative", (x, df), _student_t_cdf(x, df))
            add("StudentT_Survival", "K_STATS_StudentT_Survival", (x, df), _student_t_sf(x, df))
        for p in [mp.mpf("0.001"), mp.mpf("0.05"), mp.mpf("0.5"), mp.mpf("0.95"), mp.mpf("0.999")]:
            # The median is exactly zero, where a relative error is undefined:
            # it is scored on absolute error under exact_median (#22).
            add("StudentT_InverseCumulative", "K_STATS_StudentT_InverseCumulative", (p, df), _student_t_ppf(p, df),
                regime="exact_median" if p == mp.mpf("0.5") else None)
    for x, df in _STUDENT_T_631:
        x, df = mp.mpf(x), mp.mpf(df)
        add("StudentT_Cumulative", "K_STATS_StudentT_Cumulative", (x, df), _student_t_cdf(x, df))

    # --- Chi-square ---
    for df in [mp.mpf(1), mp.mpf(2), mp.mpf(5), mp.mpf(30), mp.mpf(100)]:
        for x in [mp.mpf("0.5"), mp.mpf(1), mp.mpf(5), mp.mpf(20), mp.mpf(80)]:
            add("ChiSquare_Cumulative", "K_STATS_ChiSquare_Cumulative", (x, df), _chi2_cdf(x, df))
            add("ChiSquare_Survival", "K_STATS_ChiSquare_Survival", (x, df), _chi2_sf(x, df))
        for p in [mp.mpf("0.001"), mp.mpf("0.05"), mp.mpf("0.5"), mp.mpf("0.95"), mp.mpf("0.999")]:
            add("ChiSquare_InverseCumulative", "K_STATS_ChiSquare_InverseCumulative", (p, df), _chi2_ppf(p, df))

    # --- F ---
    for d1, d2 in [(mp.mpf(1), mp.mpf(1)), (mp.mpf(5), mp.mpf(2)), (mp.mpf(10), mp.mpf(30)), (mp.mpf(100), mp.mpf(100))]:
        for x in [mp.mpf("0.25"), mp.mpf(1), mp.mpf(2), mp.mpf(10)]:
            add("F_Cumulative", "K_STATS_F_Cumulative", (x, d1, d2), _f_cdf(x, d1, d2))
            add("F_Survival", "K_STATS_F_Survival", (x, d1, d2), _f_sf(x, d1, d2))
        for p in [mp.mpf("0.05"), mp.mpf("0.5"), mp.mpf("0.95")]:
            add("F_InverseCumulative", "K_STATS_F_InverseCumulative", (p, d1, d2), _f_ppf(p, d1, d2))


    # ===================== NORMAL FAMILY =====================

    # --- Standard Normal ---
    for z in [mp.mpf("-2"), mp.mpf("-0.5"), mp.mpf("0.5"), mp.mpf(1), mp.mpf("1.96"), mp.mpf(3)]:
        add("NormalStandard_Density", "K_STATS_NormalStandard_Density", (z,), _phi(z))
        add("NormalStandard_Cumulative", "K_STATS_NormalStandard_Cumulative", (z,), _Phi(z))
        # Survival at the Double the exporter passes (#159): 1.96 is not representable.
        add("NormalStandard_Survival", "K_STATS_NormalStandard_Survival", (z,), _Phi_sf(mp.mpf(float(z))))
    for pq in [mp.mpf("0.01"), mp.mpf("0.25"), mp.mpf("0.5"), mp.mpf("0.975"), mp.mpf("0.999")]:
        add("NormalStandard_InverseCumulative", "K_STATS_NormalStandard_InverseCumulative", (pq,), _Phi_inv(pq))
        add("NormalStandard_InverseSurvival", "K_STATS_NormalStandard_InverseSurvival", (pq,), -_Phi_inv(pq))
        add("NormalStandard_InverseCumulativeFast", "K_STATS_NormalStandard_InverseCumulativeFast", (pq,), _Phi_inv(pq))
    # Where the refinement residual CDF(X) - P used to be lost in the rounding of
    # its two terms (#629): around the median, and towards P = 1. Both seams of
    # the central residual, 0.3 and 0.7, are among the points.
    for pq in _NORMAL_INV_MEDIAN:
        add("NormalStandard_InverseCumulative", "K_STATS_NormalStandard_InverseCumulative", (pq,), _Phi_inv(pq))
        add("NormalStandard_InverseSurvival", "K_STATS_NormalStandard_InverseSurvival", (pq,), -_Phi_inv(pq))
    for pq, regime in _NORMAL_INV_NEAR_ONE:
        add("NormalStandard_InverseCumulative", "K_STATS_NormalStandard_InverseCumulative", (pq,), _Phi_inv(pq),
            claim="measured", metric="rel", regime=regime)
    for lo, up in [(mp.mpf("-1.96"), mp.mpf("1.96")), (mp.mpf("-1"), mp.mpf(2)), (mp.mpf("0"), mp.mpf(3))]:
        add("NormalStandard_IntervalProbability", "K_STATS_NormalStandard_IntervalProbability", (lo, up), _Phi(up) - _Phi(lo))

    # --- General Normal ---
    for (x, m, sd) in [(mp.mpf("1.96"), mp.mpf(0), mp.mpf(1)), (mp.mpf(110), mp.mpf(100), mp.mpf(15)),
                       (mp.mpf(3), mp.mpf(5), mp.mpf(2))]:
        z = (x - m) / sd
        add("Normal_Density", "K_STATS_Normal_Density", (x, m, sd), _phi(z) / sd)
        add("Normal_Cumulative", "K_STATS_Normal_Cumulative", (x, m, sd), _Phi(z))
        zb = (mp.mpf(float(x)) - mp.mpf(float(m))) / mp.mpf(float(sd))   # at the Doubles (#159)
        add("Normal_Survival", "K_STATS_Normal_Survival", (x, m, sd), _Phi_sf(zb))
        add("Normal_ZScore", "K_STATS_Normal_ZScore", (x, m, sd), z)
    for (pq, m, sd) in [(mp.mpf("0.99"), mp.mpf(100), mp.mpf(15)), (mp.mpf("0.025"), mp.mpf(10), mp.mpf(2))]:
        add("Normal_InverseCumulative", "K_STATS_Normal_InverseCumulative", (pq, m, sd), m + sd * _Phi_inv(pq))
        add("Normal_InverseSurvival", "K_STATS_Normal_InverseSurvival", (pq, m, sd), m - sd * _Phi_inv(pq))

    # --- Lognormal ---
    for (x, ml, sl) in [(mp.mpf(1), mp.mpf(0), mp.mpf(1)), (mp.mpf(2), mp.mpf("0.5"), mp.mpf("0.25")),
                        (mp.mpf("0.5"), mp.mpf(0), mp.mpf(1))]:
        zz = (mp.log(x) - ml) / sl
        add("Lognormal_Density", "K_STATS_Lognormal_Density", (x, ml, sl), _phi(zz) / (x * sl))
        add("Lognormal_Cumulative", "K_STATS_Lognormal_Cumulative", (x, ml, sl), _Phi(zz))
        add("Lognormal_Survival", "K_STATS_Lognormal_Survival", (x, ml, sl), _Phi_sf(zz))
    # Deep-underflow regression for the log-domain density reconstruction: |Z| = 40,
    # so the naive phi(Z)/(X*sl) underflows its numerator to zero, yet the density
    # (~1.6E-305) is representable. MeanLog = 0 keeps Z clean, isolating the density
    # path from input conditioning. This row fails on the old form, passes on the fix.
    for (x, ml, sl) in [(mp.e ** -100, mp.mpf(0), mp.mpf("2.5"))]:
        zz = (mp.log(x) - ml) / sl
        add("Lognormal_Density", "K_STATS_Lognormal_Density", (x, ml, sl), _phi(zz) / (x * sl))
    for (pq, ml, sl) in [(mp.mpf("0.5"), mp.mpf(0), mp.mpf(1)), (mp.mpf("0.025"), mp.mpf(0), mp.mpf(1))]:
        add("Lognormal_InverseCumulative", "K_STATS_Lognormal_InverseCumulative", (pq, ml, sl), mp.e ** (ml + sl * _Phi_inv(pq)))
        add("Lognormal_InverseSurvival", "K_STATS_Lognormal_InverseSurvival", (pq, ml, sl), mp.e ** (ml - sl * _Phi_inv(pq)))
    for (ml, sl) in [(mp.mpf(0), mp.mpf(1)), (mp.mpf("0.5"), mp.mpf("0.25"))]:
        add("Lognormal_Mean", "K_STATS_Lognormal_Mean", (ml, sl), mp.e ** (ml + sl * sl / 2))
        add("Lognormal_Variance", "K_STATS_Lognormal_Variance", (ml, sl), (mp.e ** (sl * sl) - 1) * mp.e ** (2 * ml + sl * sl))
        add("Lognormal_StdDev", "K_STATS_Lognormal_StdDev", (ml, sl), mp.sqrt((mp.e ** (sl * sl) - 1) * mp.e ** (2 * ml + sl * sl)))
    # Lognormal_ParametersFromMeanStdDev is not generated here (#89). Its
    # committed rows (two outputs, param_meanlog and param_stddevlog) belong to
    # the density_helpers evidence set; test_grid_regeneration.py pins that.


    # ===================== CONTINUOUS FAMILY =====================
    # Claims come from accuracy_contracts.csv. Exponential is parameterized by
    # RATE (Lambda), not scale.

    # --- Gamma(X, Shape k, ScaleParam theta) ---
    for (x, k, th) in [(mp.mpf(2), mp.mpf(2), mp.mpf(1)), (mp.mpf(5), mp.mpf(3), mp.mpf(2)),
                       (mp.mpf("0.5"), mp.mpf("1.5"), mp.mpf(1))]:
        add("Gamma_Density", "K_STATS_Gamma_Density", (x, k, th), _gamma_pdf(x, k, th))
        add("Gamma_Cumulative", "K_STATS_Gamma_Cumulative", (x, k, th), _gamma_cdf(x, k, th))
        add("Gamma_Survival", "K_STATS_Gamma_Survival", (x, k, th), _gamma_sf(x, k, th))
    for (pq, k, th) in [(mp.mpf("0.5"), mp.mpf(2), mp.mpf(1)), (mp.mpf("0.95"), mp.mpf(3), mp.mpf(2))]:
        add("Gamma_InverseCumulative", "K_STATS_Gamma_InverseCumulative", (pq, k, th), _gamma_ppf(pq, k, th))
    for (k, th) in [(mp.mpf(2), mp.mpf(3)), (mp.mpf(5), mp.mpf(2))]:
        add("Gamma_Mean", "K_STATS_Gamma_Mean", (k, th), mp.mpf(k) * mp.mpf(th))
        add("Gamma_Variance", "K_STATS_Gamma_Variance", (k, th), mp.mpf(k) * mp.mpf(th) ** 2)
        add("Gamma_StdDev", "K_STATS_Gamma_StdDev", (k, th), mp.sqrt(mp.mpf(k)) * mp.mpf(th))

    # --- Beta(X, Alpha a, Beta b) ---
    for (x, a, b) in [(mp.mpf("0.5"), mp.mpf(2), mp.mpf(2)), (mp.mpf("0.3"), mp.mpf(2), mp.mpf(5)),
                      (mp.mpf("0.8"), mp.mpf(5), mp.mpf(1))]:
        add("Beta_Density", "K_STATS_Beta_Density", (x, a, b), _beta_pdf(x, a, b))
        add("Beta_Cumulative", "K_STATS_Beta_Cumulative", (x, a, b), _beta_cdf(x, a, b))
        add("Beta_Survival", "K_STATS_Beta_Survival", (x, a, b), _beta_sf(x, a, b))
    # Where the route in one Double passed the balanced guarantee (#626)
    for function, x, a, b in _beta_626_points():
        args = (mp.mpf(x), mp.mpf(a), mp.mpf(b))
        add(function, "K_STATS_" + function, args,
            (_cf_ibeta_upper if function == "Beta_Survival" else _cf_ibeta)(*args))
    for (pq, a, b) in [(mp.mpf("0.5"), mp.mpf(2), mp.mpf(2)), (mp.mpf("0.95"), mp.mpf(2), mp.mpf(5))]:
        add("Beta_InverseCumulative", "K_STATS_Beta_InverseCumulative", (pq, a, b), _beta_ppf(pq, a, b))
    for (a, b) in [(mp.mpf(2), mp.mpf(3)), (mp.mpf(5), mp.mpf(2))]:
        add("Beta_Mean", "K_STATS_Beta_Mean", (a, b), mp.mpf(a) / (mp.mpf(a) + mp.mpf(b)))
        add("Beta_Variance", "K_STATS_Beta_Variance", (a, b), mp.mpf(a) * mp.mpf(b) / ((mp.mpf(a) + mp.mpf(b)) ** 2 * (mp.mpf(a) + mp.mpf(b) + 1)))
        add("Beta_StdDev", "K_STATS_Beta_StdDev", (a, b), mp.sqrt(mp.mpf(a) * mp.mpf(b) / ((mp.mpf(a) + mp.mpf(b)) ** 2 * (mp.mpf(a) + mp.mpf(b) + 1))))

    # --- Exponential(X, Lambda=rate) ---
    for (x, lam) in [(mp.mpf(1), mp.mpf(1)), (mp.mpf("0.5"), mp.mpf(2)), (mp.mpf(3), mp.mpf("0.5"))]:
        lam = mp.mpf(lam)
        add("Exponential_Density", "K_STATS_Exponential_Density", (x, lam), lam * mp.e ** (-lam * mp.mpf(x)))
        add("Exponential_Cumulative", "K_STATS_Exponential_Cumulative", (x, lam), 1 - mp.e ** (-lam * mp.mpf(x)))
        add("Exponential_Survival", "K_STATS_Exponential_Survival", (x, lam), mp.e ** (-lam * mp.mpf(x)))
    for (pq, lam) in [(mp.mpf("0.5"), mp.mpf(1)), (mp.mpf("0.95"), mp.mpf(2))]:
        add("Exponential_InverseCumulative", "K_STATS_Exponential_InverseCumulative", (pq, lam), -mp.log(1 - mp.mpf(pq)) / mp.mpf(lam))

    # --- Weibull(X, Shape k, ScaleParam lam) ---
    for (x, k, lam) in [(mp.mpf(1), mp.mpf("1.5"), mp.mpf(1)), (mp.mpf(2), mp.mpf(2), mp.mpf(2)),
                        (mp.mpf("0.5"), mp.mpf(3), mp.mpf(1))]:
        k2, lam2 = mp.mpf(k), mp.mpf(lam)
        add("Weibull_Density", "K_STATS_Weibull_Density", (x, k, lam), (k2 / lam2) * (mp.mpf(x) / lam2) ** (k2 - 1) * mp.e ** (-(mp.mpf(x) / lam2) ** k2))
        add("Weibull_Cumulative", "K_STATS_Weibull_Cumulative", (x, k, lam), 1 - mp.e ** (-(mp.mpf(x) / lam2) ** k2))
        add("Weibull_Survival", "K_STATS_Weibull_Survival", (x, k, lam), mp.e ** (-(mp.mpf(x) / lam2) ** k2))
    for (pq, k, lam) in [(mp.mpf("0.5"), mp.mpf("1.5"), mp.mpf(1)), (mp.mpf("0.95"), mp.mpf(2), mp.mpf(2))]:
        add("Weibull_InverseCumulative", "K_STATS_Weibull_InverseCumulative", (pq, k, lam), mp.mpf(lam) * (-mp.log(1 - mp.mpf(pq))) ** (1 / mp.mpf(k)))
    for (k, lam) in [(mp.mpf("1.5"), mp.mpf(1)), (mp.mpf(2), mp.mpf(2))]:
        add("Weibull_Mean", "K_STATS_Weibull_Mean", (k, lam), _weibull_mean(k, lam))
        add("Weibull_Variance", "K_STATS_Weibull_Variance", (k, lam), _weibull_var(k, lam))
        add("Weibull_StdDev", "K_STATS_Weibull_StdDev", (k, lam), mp.sqrt(_weibull_var(k, lam)))

    # --- Uniform(X, LowerBound a, UpperBound b) ---
    for (x, a, b) in [(mp.mpf(3), mp.mpf(0), mp.mpf(10)), (mp.mpf("2.5"), mp.mpf(1), mp.mpf(4))]:
        a2, b2 = mp.mpf(a), mp.mpf(b)
        add("Uniform_Density", "K_STATS_Uniform_Density", (x, a, b), 1 / (b2 - a2))
        add("Uniform_Cumulative", "K_STATS_Uniform_Cumulative", (x, a, b), (mp.mpf(x) - a2) / (b2 - a2))
        add("Uniform_Survival", "K_STATS_Uniform_Survival", (x, a, b), (b2 - mp.mpf(x)) / (b2 - a2))
    for (pq, a, b) in [(mp.mpf("0.5"), mp.mpf(0), mp.mpf(10)), (mp.mpf("0.9"), mp.mpf(1), mp.mpf(4))]:
        add("Uniform_InverseCumulative", "K_STATS_Uniform_InverseCumulative", (pq, a, b), mp.mpf(a) + mp.mpf(pq) * (mp.mpf(b) - mp.mpf(a)))

    # --- envelope_domain (#159); claim "measured" as the committed rows carry ---
    _env = dict(claim="measured", metric="rel", regime="envelope_domain")
    for df in _ENV_CHI_DF:
        for z in (-1, 0, 1):
            # Round the design point to its Double once. Printing it to 17
            # digits first and parsing that would round twice and can land on
            # the neighbouring Double (it does at df = 1E8, z = +1).
            x = mp.mpf(float(mp.mpf(df) + z * mp.sqrt(2 * mp.mpf(df))))
            add("ChiSquare_Cumulative", "K_STATS_ChiSquare_Cumulative", (x, df),
                _env_chi_cdf(x, df), **_env)
            add("ChiSquare_Survival", "K_STATS_ChiSquare_Survival", (x, df),
                _env_chi_sf(x, df), **_env)
    for df in _ENV_T_DF:
        for t in _ENV_T_X:
            add("StudentT_Cumulative", "K_STATS_StudentT_Cumulative", (t, df),
                _student_t_cdf(t, df), **_env)
            add("StudentT_Survival", "K_STATS_StudentT_Survival", (t, df),
                _student_t_sf(t, df), **_env)
    for d1, d2 in _ENV_F_DF:
        for f in _ENV_F_X:
            add("F_Cumulative", "K_STATS_F_Cumulative", (f, d1, d2),
                _env_f_cdf(f, d1, d2), **_env)
            add("F_Survival", "K_STATS_F_Survival", (f, d1, d2),
                _env_f_sf(f, d1, d2), **_env)

    rows += build_discrete_rows()
    rows += build_deep_tail_rows()
    rows += build_tiny_unbalanced_rows()
    rows += build_positive_ratio_rows()
    rows += build_gamma_inverse_scale_rows()

    # --- PROB_LogGamma regime evidence, promoted from loggamma_regimes_study ---
    for _z, _reg in _LOGGAMMA_POINTS:
        # _loggamma IS decorated, but canonicalise explicitly so both call sites
        # read the same and neither depends on the decorator list.
        _zz = D(mp.mpf(_z))
        # The embedded regime must agree with the classifier, except that the
        # two exact zeros are folded into near_zero: they carry the same
        # absolute-error contract and cannot participate in a relative one.
        _cls = _loggamma_regime(_zz)
        assert _reg == _cls or (_reg == "near_zero" and _cls in ("near_zero", "general")), \
            f"LogGamma regime mismatch at {_z}: table={_reg} classifier={_cls}"
        add("LogGamma", "PROB_LogGamma", (_zz,), _loggamma(_zz), regime=_reg,
            pending_contract=True)

    # --- PROB_TryLogGamma1p evidence, promoted from loggamma1p_study ---
    for _x, _reg in _LOGGAMMA1P_POINTS:
        # Canonicalise HERE. _loggamma1p_reference is not in the decorator list
        # - that list was fixed when the decorators were introduced and does not
        # know about functions added since - so without this the reference would
        # be evaluated at the exact decimal rather than at the Double the
        # exporter delivers. Measured cost of getting this wrong: 8.2E-17 at
        # x = 1.0000000000000001E-5, against a contract floor of 1.4E-16.
        _xx = D(mp.mpf(_x))
        add("LogGamma1p", "PROB_TryLogGamma1p", (_xx,),
            _loggamma1p_reference(_xx), regime=_reg, pending_contract=True)

    return rows



# Canonicalise the arguments of every reference helper. Placed after all
# definitions and before any call. Idempotent, so a helper calling another
# is unaffected. _bisect takes a callable and logspace takes design bounds,
# so both are excluded.
for _f in (
        "_loggamma",
        "_loggamma_halfdiff",
        "_stirling_error",
        "_logchoose",
        "_student_t_pdf",
        "_student_t_cdf",
        "_student_t_sf",
        "_chi2_cdf",
        "_chi2_sf",
        "_f_cdf",
        "_f_sf",
        "_gamma_pdf",
        "_gamma_cdf",
        "_gamma_sf",
        "_beta_pdf",
        "_beta_cdf",
        "_beta_sf",
        "_weibull_mean",
        "_weibull_var",
        "_binom_pmf",
        "_binom_logpmf",
        "_binom_cdf",
        "_binom_sf",
        "_pois_pmf",
        "_pois_logpmf",
        "_pois_cdf",
        "_pois_sf",
        "_geo_pmf",
        "_geo_logpmf",
        "_geo_cdf",
        "_geo_sf",
        "_nb_pmf",
        "_nb_logpmf",
        "_nb_cdf",
        "_nb_sf",
        "_hy_pmf",
        "_hy_logpmf",
        "_hy_cdf",
        "_hy_sf",
        "_du_pmf",
        "_du_logpmf",
        "_du_cdf",
        "_du_sf",
        "_du_mean",
        "_du_var",
        "_dt_inv_surv",
        "_tu_logbeta",
        "_tu_beta_density",
        "_tu_beta_cdf",
        "_tu_f_density",
        "_tu_f_cdf",
        "_tu_beta_sf",
        "_tu_f_sf",
        "_env_chi_cdf",
        "_env_chi_sf",
        "_env_f_cdf",
        "_env_f_sf",
):
    globals()[_f] = _canonical_args(globals()[_f])

# Quantile helpers suspend canonicalisation while they bisect.
for _f in (
        "_student_t_ppf",
        "_chi2_ppf",
        "_f_ppf",
        "_gamma_ppf",
        "_beta_ppf",
        "_binom_inv",
        "_pois_inv",
        "_geo_inv",
        "_nb_inv",
        "_hy_inv",
        "_du_inv",
):
    globals()[_f] = _solving(globals()[_f])


def compare_with_grid(gen_rows, grid_rows):
    """
    Classify every canonical identity against the committed grid.

    Report only: nothing here decides what the grid should become. Grid rows the
    generator does not emit are RETAINED - absence from the generator is never a
    reason to delete, because many committed rows were promoted from study
    folders the generator knows nothing about.
    """
    from _grid_safety import canonical_key
    grid = {canonical_key(r): r for r in grid_rows}
    gen = {canonical_key(r): r for r in gen_rows}
    counts = {"unchanged": 0, "reference_differs": 0, "metadata_differs": 0,
              "generator_only": 0, "grid_only_retained": 0}
    for k, n in gen.items():
        g = grid.get(k)
        if g is None:
            counts["generator_only"] += 1
        elif g.get("reference", "") != n.get("reference", ""):
            counts["reference_differs"] += 1
        elif any(g.get(c, "") != n.get(c, "")
                 for c in ("claim", "metric", "expected_error")):
            counts["metadata_differs"] += 1
        else:
            counts["unchanged"] += 1
    counts["grid_only_retained"] = sum(1 for k in grid if k not in gen)
    return counts


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="Build 50-digit reference rows. Report only unless --out "
                    "names a NON-authoritative file; never writes the committed grid.")
    ap.add_argument("--digits", type=int, default=50)
    ap.add_argument("--grid", default=None,
                    help="grid to compare against, read only "
                         "(default: the committed probability_accuracy_grid.csv)")
    ap.add_argument("--out", default=None,
                    help="also write the reference rows here; refused for the "
                         "committed main/holdout grid and for any existing file "
                         "that already carries observations")
    args = ap.parse_args(argv)

    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import _grid_safety as gs
    grid_path = args.grid or gs.COMMITTED_GRID

    # Refuse a bad target BEFORE spending time on the build, and before anything
    # could be opened for writing.
    if args.out:
        why = gs.refuse_reference_output(args.out, grid_path)
        if why:
            print(f"REFUSING: {why}.")
            print("  Reference output goes to a non-authoritative file. Change the")
            print("  committed grid with promote_grid_rows.py or migrate_references.py.")
            return 2

    mp.mp.dps = args.digits
    rows = build_rows()

    # Stamp the envelope marker from each row's own args (single-sourced predicate),
    # so the gate/holdout can distinguish an expected #NUM! from an unexpected error.
    from _contract_eval import predicted_expected_error
    for r in rows:
        r["expected_error"] = "1" if predicted_expected_error(
            r.get("function", ""), r.get("arg2", ""), r.get("arg3", "")) else ""

    dup = gs.duplicate_keys(rows)
    if dup:
        print(f"REFUSING: the generator emits {len(dup)} duplicate canonical key(s);")
        print("  a duplicate row is ambiguous evidence, not a tie to break.")
        for k, n in sorted(dup.items())[:10]:
            print(f"   x{n}  {gs.describe_key(k)}")
        return 1

    print(f"generated {len(rows)} reference rows at {args.digits} digits "
          f"({_dt.date.today().isoformat()})")

    if os.path.exists(grid_path):
        grid = gs.read_grid(grid_path)
        gdup = gs.duplicate_keys(grid)
        if gdup:
            print(f"REFUSING: {grid_path} has {len(gdup)} duplicate canonical key(s).")
            for k, n in sorted(gdup.items())[:10]:
                print(f"   x{n}  {gs.describe_key(k)}")
            return 1
        c = compare_with_grid(rows, grid)
        print(f"\ncompared with {grid_path} ({len(grid)} rows, read only):")
        print(f"  unchanged                {c['unchanged']:5d}")
        print(f"  reference differs        {c['reference_differs']:5d}")
        print(f"  metadata differs         {c['metadata_differs']:5d}")
        print(f"  generator only           {c['generator_only']:5d}")
        print(f"  grid only, retained      {c['grid_only_retained']:5d}   "
              f"(never deleted by this tool)")
        print("  reconcile_grid.py gives the row-level breakdown.")
    else:
        print(f"\nno grid at {grid_path}; comparison skipped")

    if args.out:
        for r in rows:
            r["observed_vba"] = ""
        gs.write_grid(args.out, rows)
        print(f"\nwrote {args.out}: {len(rows)} reference rows "
              f"(non-authoritative; observed_vba blank)")
    else:
        print("\nreport only: nothing written.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
