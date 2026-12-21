"""#518: the Beta inverse at small shapes, in plain binary64, line by line.

A port of the procedures K_STATS_Beta_InverseCumulative reaches when both
shapes are below one and the incomplete-beta factor does not take Loader's
form (A + B < 1000 and a shape below 0.5):

    PROB_LogGamma (series branch, reflection, Lanczos), PROB_LogBeta,
    PROB_TryBetaContinuedFraction, PROB_TryBetaTailsPair (Binary64 = True),
    the first loop of PROB_TryBetaInvRegularized with its neighbour choice,
    and the round-trip check through PROB_TryBetaRegularized.

Anything else the source would do (the pair loop of #359, the Loader factor,
the legacy path of #35) raises NotModelled: a point that needs it is reported
as not modelled, never guessed.

CANDIDATE (small_factor=True) changes one thing, the factor of the incomplete
beta when A + B is at most PROB_LG1P_SERIES_MAX. The source forms

    Bt / A = exp(A log x + B log y - LogBeta(A, B)) / A

where LogBeta is LogGamma(A) + LogGamma(B) - LogGamma(A + B), three terms of
size log(1 / shape) that cancel to a few units: their rounding is carried into
the exponential at the size of the terms. The candidate writes the same factor
as

    Bt / A = B / (A + B) * exp(A log x + B log y
                               + L(A + B) - L(A) - L(B)),  L(z) = log Gamma(1 + z)

since 1 / (A Beta(A, B)) = B / (A + B) * Gamma(1 + A + B) / (Gamma(1 + A) Gamma(1 + B)).
Every term in the exponent is small, so its rounding stays small; this is the
treatment of the beta function at small shapes in DiDonato and Morris,
Algorithm 708 (gam1, gamln1). The upper branch is the same with A and B exchanged.
Nothing else changes.

Python floats are IEEE binary64 with round-to-nearest, as VBA's Double; math.log
and math.exp may differ from the VBA runtime in the last bit, which the fidelity
check against the Excel observations measures.
"""
import math

# ---------------------------------------------------------------------------
# Constants, as the source writes them (VBA evaluates the sums in binary64)
# ---------------------------------------------------------------------------
PROB_PI = 3.14159265358979 + 3.10862446895044E-15
PROB_HALF_LOG_TWO_PI = 0.918938533204672 + 6.66133814775094E-16
PROB_MACH_EPS = 2.22044604925031E-16
PROB_FPMIN = 1E-300
PROB_BETA_MAX_ITER = 100000
PROB_BETAINV_FAST_ITER = 60
PROB_BETAINV_FAST_EPS = 8.9E-16
PROB_BETAINV_ROUNDTRIP_TOL = 0.000001
PROB_NUM_EPS = 0.00000000000003
PROB_IBETA_LOADER_MIN_SHAPE = 1000.0
PROB_IBETA_LOADER_MIN_EACH = 0.5
PROB_LOGBETA_STABLE_RATIO = 0.1
PROB_LG1P_SERIES_MAX = 0.25
PROB_LANCZOS_G = 7.0
LANCZOS = (0.99999999999981, 676.520368121885, -1259.1392167224, 771.323428777653,
           -176.615029162141, 12.5073432786869, -0.13857109526572,
           9.98436957801957E-06, 1.50563273514931E-07)
LG1P = (-0.577215664901532 - 8.88178419700125E-16, 0.822467033424113, -0.400685634386531,
        0.270580808427785, -0.207385551028674, 0.169557176997408, -0.144049896768846,
        0.125509669524743, -0.111334265869565, 0.100099457512782, -0.090954017145829,
        0.083353840546109, -7.69325164113522E-02, 7.14329462953613E-02,
        -6.66687058824205E-02, 0.062500955141213, -5.88239786586846E-02,
        5.55557676274036E-02, -5.26316793796167E-02, 5.00000476981017E-02,
        -4.76190703301422E-02, 4.54545562932047E-02, -4.34782660530403E-02,
        4.16666691503412E-02, -4.00000011921401E-02, 3.84615390346752E-02)


class NotModelled(Exception):
    pass


class Failed(Exception):
    """The source returns FALSE (the worksheet shows #NUM!)."""


# Forward evaluations, for the cost comparison; reset by the caller
COUNTS = {"forward": 0, "cf_terms": 0, "log": 0, "exp": 0, "series": 0}


def _log(x):
    COUNTS["log"] += 1
    return math.log(x)


def _exp(x):
    COUNTS["exp"] += 1
    try:
        r = math.exp(x)
    except OverflowError:
        return None
    return r if math.isfinite(r) else None


# ---------------------------------------------------------------------------
# Log-gamma
# ---------------------------------------------------------------------------
def log_gamma1p_series(x):
    COUNTS["series"] += 1
    acc = LG1P[25]
    for c in reversed(LG1P[:25]):
        acc = acc * x + c
    return acc * x


def log_gamma(z):
    if z <= PROB_LG1P_SERIES_MAX:
        return log_gamma1p_series(z) - _log(z)
    if z < 0.5:
        return _log(PROB_PI) - _log(math.sin(PROB_PI * z)) - log_gamma(1.0 - z)
    zm1 = z - 1.0
    x = LANCZOS[0]
    for k in range(1, 9):
        x = x + LANCZOS[k] / (zm1 + k)
    t = zm1 + PROB_LANCZOS_G + 0.5
    return PROB_HALF_LOG_TWO_PI + (zm1 + 0.5) * _log(t) - t + _log(x)


def log_gamma1p(x):
    """PROB_TryLogGamma1p for 0 <= x."""
    if x == 0.0:
        return 0.0
    if x > PROB_LG1P_SERIES_MAX:
        return log_gamma(1.0 + x)
    return log_gamma1p_series(x)


def log_beta(a, b):
    if (b == 0.5 and a >= 1.0) or (a == 0.5 and b >= 1.0):
        raise NotModelled("LogBeta half branch")
    large, small = (a, b) if a >= b else (b, a)
    if large >= 1.0 and small / large < PROB_LOGBETA_STABLE_RATIO:
        raise NotModelled("LogBeta stable-ratio branch")
    return log_gamma(a) + log_gamma(b) - log_gamma(a + b)


# ---------------------------------------------------------------------------
# Incomplete beta
# ---------------------------------------------------------------------------
def continued_fraction(a, b, x, stop):
    qab, qap, qam = a + b, a + 1.0, a - 1.0
    c = 1.0
    d = 1.0 - qab * x / qap
    if abs(d) < PROB_FPMIN:
        d = PROB_FPMIN
    d = 1.0 / d
    h = d
    for m in range(1, PROB_BETA_MAX_ITER + 1):
        COUNTS["cf_terms"] += 1
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        if abs(d) < PROB_FPMIN:
            d = PROB_FPMIN
        c = 1.0 + aa / c
        if abs(c) < PROB_FPMIN:
            c = PROB_FPMIN
        d = 1.0 / d
        h = h * d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        if abs(d) < PROB_FPMIN:
            d = PROB_FPMIN
        c = 1.0 + aa / c
        if abs(c) < PROB_FPMIN:
            c = PROB_FPMIN
        d = 1.0 / d
        delta = d * c
        h = h * delta
        if abs(delta - 1.0) <= stop:
            return h
    raise Failed("continued fraction")


def uses_loader(a, b):
    return a + b >= PROB_IBETA_LOADER_MIN_SHAPE or (
        a >= PROB_IBETA_LOADER_MIN_EACH and b >= PROB_IBETA_LOADER_MIN_EACH)


def small_factor_applies(a, b):
    return a + b <= PROB_LG1P_SERIES_MAX


def tails(x, a, b, small_factor=False, stop=PROB_BETAINV_FAST_EPS, branch=None):
    """PROB_TryBetaTailsPair with Binary64 = True: (lower, upper).

    branch (exploratory, C3): None takes the source's rule, x below the mean
    computes the lower tail directly; "lower" or "upper" forces the tail that
    is computed directly, the other being its complement.
    """
    COUNTS["forward"] += 1
    if x <= 0.0:
        return 0.0, 1.0
    y = 1.0 - x
    if y <= 0.0:
        return 1.0, 0.0
    if uses_loader(a, b):
        raise NotModelled("Loader factor")
    lower_branch = x < (a + 1.0) / (a + b + 2.0) if branch is None else branch == "lower"
    if small_factor and small_factor_applies(a, b):
        # Candidate: 1 / (s Beta(a, b)) = t / (a + b) * G(1+a+b) / (G(1+a) G(1+b)),
        # s the shape the branch divides by and t the other one
        log_part = (a * _log(x) + b * _log(y)
                    + log_gamma1p(a + b) - log_gamma1p(a) - log_gamma1p(b))
        part = _exp(log_part)
        if part is None:
            raise Failed("factor overflow")
        other = b if lower_branch else a
        if lower_branch:
            value = part * (other / (a + b)) * continued_fraction(a, b, x, stop)
        else:
            value = part * (other / (a + b)) * continued_fraction(b, a, y, stop)
    else:
        log_bt = a * _log(x) + b * _log(y) - log_beta(a, b)
        bt = _exp(log_bt)
        if bt is None:
            raise Failed("factor overflow")
        if lower_branch:
            value = bt * continued_fraction(a, b, x, stop) / a
        else:
            value = bt * continued_fraction(b, a, y, stop) / b
    value = min(max(value, 0.0), 1.0)
    return (value, 1.0 - value) if lower_branch else (1.0 - value, value)


def regularized(x, a, b, small_factor=False):
    """I_x(a, b) as the round-trip check reads it (PROB_TryBetaRegularized).

    Modelled by the same factor and the fraction stopped at PROB_NUM_EPS; the
    check only compares at a tolerance of 1E-6 of the tail.
    """
    return tails(x, a, b, small_factor, stop=PROB_NUM_EPS)[0]


# ---------------------------------------------------------------------------
# Inverse
# ---------------------------------------------------------------------------
# PROB_BETAINV_DIRECT_MIN: the matched tail is forced only where U and 1 - U
# are at least this; 0 is the rule as first registered (no guard)
DIRECT_MIN = 0.0


def inverse(p, a, b, small_factor=False, direct_matched_tail=False):
    """K_STATS_Beta_InverseCumulative(p, a, b): x, or Failed.

    direct_matched_tail (exploratory, C3): the residual computes the tail it
    matches directly, never as the complement of the other one.
    """
    complement = 1.0 - p
    lower_half, _ = tails(0.5, a, b, small_factor)
    if p <= lower_half:
        direct, sa, sb, t_lower, t_upper = True, a, b, p, complement
    else:
        direct, sa, sb, t_lower, t_upper = False, b, a, complement, p
    if t_lower >= 1.0:
        raise NotModelled("legacy path of #35")
    match_lower = t_lower <= t_upper
    target = t_lower
    lb = log_beta(sa, sb)

    if sa > 1.0 and sb > 1.0:
        raise NotModelled("AS 109 seed")
    u = _exp((_log(target) + _log(sa) + lb) / sa)
    if u is None:
        u = 0.5
    if u <= 0.0 or u >= 1.0 or not math.isfinite(u):
        u = 0.5 * target + 0.25

    mean = (sa + 1.0) / (sa + sb + 2.0)
    match_target = t_lower if match_lower else t_upper

    def residual(v):
        branch = None
        if direct_matched_tail and min(v, 1.0 - v) >= DIRECT_MIN:
            branch = "lower" if match_lower else "upper"
        lo, up = tails(v, sa, sb, small_factor, branch=branch)
        return lo - match_target if match_lower else match_target - up

    low, high = 0.0, 1.0
    settled = False
    for _ in range(PROB_BETAINV_FAST_ITER):
        r = residual(u)
        if r < 0.0:
            low = max(low, u)
        else:
            high = min(high, u)
        density = 0.0
        if 0.0 < u < 1.0:
            density = _exp((sa - 1.0) * _log(u) + (sb - 1.0) * _log(1.0 - u) - lb) or 0.0
        if density <= 0.0:
            new = 0.5 * (low + high)
        else:
            new = u - r / density
            if new <= low or new >= high:
                new = 0.5 * (low + high)
        if abs(new - u) <= PROB_MACH_EPS * abs(new) or new == u:
            u = new
            settled = True
            break
        u = new
    if not (settled and 0.0 < u < mean):
        raise NotModelled("pair loop of #359")

    best_u, best = u, abs(residual(u))
    below, above = math.nextafter(u, 0.0), math.nextafter(u, 1.0)
    if below > 0.0:
        rb = residual(below)
        if abs(rb) < best:
            best_u, best = below, abs(rb)
    if above < mean:
        ra = residual(above)
        if abs(ra) < best:
            best_u = above
    u = best_u

    x, y = (u, 1.0 - u) if direct else (1.0 - u, u)
    if a < 1.0 and b < 1.0:
        round_trip = regularized(x, a, b, small_factor)
        if abs(round_trip - p) > PROB_BETAINV_ROUNDTRIP_TOL * min(p, complement):
            raise Failed("no representable interior quantile")
    return x
