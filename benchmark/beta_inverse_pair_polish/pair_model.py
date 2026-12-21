"""#518, R3: the pair residual as the VBA computes it, Double by Double.

Every operation below is the binary64 operation the VBA performs, in the same
order, so that this model and PROB_TryBetaInvPairResidual agree to the bit
(Python floats are IEEE binary64 with round to nearest). The pair logarithm
is that of benchmark/gamma_route_study/route_model.py (PROB_B64_PairLog).

    residual(u, sa, sb, match_lower, target) -> float, or raises Declined
"""
import math
import os
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "gamma_route_study"))
import route_model as RM  # noqa: E402


class Declined(Exception):
    pass


# ---------------------------------------------------------------- pair ops
def bp_sum(a, b):
    s = a + b
    v = s - a
    av = s - v
    return s, (a - av) + (b - v)


def bp_add(ah, al, bh, bl):
    s, e = bp_sum(ah, bh)
    t, f = bp_sum(al, bl)
    e = e + t
    s, e = bp_sum(s, e)
    e = e + f
    return bp_sum(s, e)


def bp_mul(ah, al, bh, bl):
    p = ah * bh
    ca = 134217729.0 * ah
    cb = 134217729.0 * bh
    ha = ca - (ca - ah)
    hb = cb - (cb - bh)
    la = ah - ha
    lb = bh - hb
    e = ha * hb - p
    e = e + ha * lb
    e = e + la * hb
    e = e + la * lb
    e = e + ah * bl
    e = e + al * bh
    e = e + al * bl
    return bp_sum(p, e)


def bp_div(ah, al, bh, bl):
    qh, ql = ah / bh, 0.0
    for _ in range(2):
        ph, pl = bp_mul(qh, ql, bh, bl)
        ph, pl = bp_add(ah, al, -ph, -pl)
        qh, ql = bp_add(qh, ql, ph / bh, 0.0)
    return qh, ql


def in_range(h, l):
    return math.isfinite(h) and math.isfinite(l) and abs(h) <= 1e100 and abs(l) <= 1e100


def words(x):
    """Hi and lo Doubles of an mpmath value (the FromWords constants)."""
    hi = float(x)
    lo = float(x - mp.mpf(hi))
    return hi, lo


with mp.workdps(60):
    LN2 = words(mp.log(2))
    ZETA2 = words(mp.zeta(2))
    ZETA3 = words(mp.zeta(3))
    # c_k = (-1)^k zeta(k) / k, k = 4 .. 30, as Doubles
    CK = {k: float((-1) ** k * mp.zeta(k) / k) for k in range(4, 31)}
DIRECT_MIN = 0.0              # PROB_BETAINV_DIRECT_MIN; 0 is the rule without the guard
FRACTION_STOP = 2.0 ** -100   # the increment stop of the pair fraction
STATS = {"evaluations": 0, "fraction_steps": 0}
EXP_TAYLOR = 9      # terms of expm1 at |s| <= 2^-9
EXP_SQUARINGS = 8


# ---------------------------------------------------------------- pieces
def pair_exp(eh, el):
    """exp(EH + EL) as a pair: K = nearest integer to EH / log 2, R = E - K log 2,
    expm1(R / 256) by Taylor, squared back eight times, scaled by 2^K."""
    if not (-700.0 <= eh <= 700.0):
        raise Declined("exponent out of range")
    k = math.floor(eh / LN2[0] + 0.5)
    th, tl = bp_mul(LN2[0], LN2[1], float(k), 0.0)
    rh, rl = bp_add(eh, el, -th, -tl)
    sh, sl = rh / 256.0, rl / 256.0                   # exact
    ah, al = 1.0, 0.0
    for j in range(EXP_TAYLOR, 1, -1):                # 1 + s/j (1 + ...)
        ah, al = bp_mul(ah, al, sh, sl)
        ah, al = bp_div(ah, al, float(j), 0.0)
        ah, al = bp_add(1.0, 0.0, ah, al)
    mh, ml = bp_mul(ah, al, sh, sl)                    # expm1(s)
    for _ in range(EXP_SQUARINGS):                     # e(2s) = e (2 + e)
        th, tl = bp_add(mh, ml, 2.0, 0.0)
        mh, ml = bp_mul(mh, ml, th, tl)
    rh, rl = bp_add(1.0, 0.0, mh, ml)
    scale = math.ldexp(1.0, k)
    return rh * scale, rl * scale


def log_gamma_ratio(a, b):
    """D = L(a + b) - L(a) - L(b), L(z) = log Gamma(1 + z), a + b <= 0.25:
    sum over k >= 2 of c_k P_k, P_k = (a + b)^k - a^k - b^k; the terms 2 and 3
    as pairs (zeta(2) ab, -zeta(3) ab (a + b)), the rest in binary64 with
    P_(k+1) = s P_k + ab (a^(k-1) + b^(k-1))."""
    ph, pl = RM.two_prod(a, b)
    d2h, d2l = bp_mul(ZETA2[0], ZETA2[1], ph, pl)
    sh, sl = bp_sum(a, b)
    th, tl = bp_mul(ph, pl, sh, sl)
    d3h, d3l = bp_mul(ZETA3[0], ZETA3[1], th, tl)
    dh, dl = bp_add(d2h, d2l, -d3h, -d3l)
    s = a + b
    ab = a * b
    pk = 3.0 * ab * s                                  # P_3
    ak, bk = a, b                                      # a^(k-2), b^(k-2) for k = 3
    rest = 0.0
    for k in range(4, 31):
        ak, bk = ak * a, bk * b                        # a^(k-2), b^(k-2)
        pk = s * pk + ab * (ak + bk)                   # P_k
        rest = rest + CK[k] * pk
    return bp_add(dh, dl, rest, 0.0)


def fraction_pair(a, b, xh, xl):
    """PROB_TryBetaContinuedFractionPair, returning its pair."""
    stop = FRACTION_STOP
    qabh, qabl = bp_add(a, 0.0, b, 0.0)
    qaph, qapl = bp_add(a, 0.0, 1.0, 0.0)
    qamh, qaml = bp_add(a, 0.0, -1.0, 0.0)
    ch, cl = 1.0, 0.0
    th, tl = bp_mul(qabh, qabl, xh, xl)
    th, tl = bp_div(th, tl, qaph, qapl)
    th, tl = bp_add(1.0, 0.0, -th, -tl)
    if not in_range(th, tl):
        raise Declined("fraction")
    if abs(th + tl) < 1e-300:
        th, tl = 1e-300, 0.0
    dh, dl = bp_div(1.0, 0.0, th, tl)
    hh, hl = dh, dl
    for m in range(1, 100001):
        STATS["fraction_steps"] += 1
        md = float(m)
        m2 = 2.0 * md
        for p in (1, 2):
            if p == 1:
                uh, ul = bp_add(b, 0.0, -md, 0.0)
                nh, nl = bp_mul(md, 0.0, uh, ul)
                nh, nl = bp_mul(nh, nl, xh, xl)
                uh, ul = bp_add(qamh, qaml, m2, 0.0)
                vh, vl = bp_add(a, 0.0, m2, 0.0)
            else:
                uh, ul = bp_add(a, 0.0, md, 0.0)
                vh, vl = bp_add(qabh, qabl, md, 0.0)
                uh, ul = -uh, -ul
                nh, nl = bp_mul(uh, ul, vh, vl)
                nh, nl = bp_mul(nh, nl, xh, xl)
                uh, ul = bp_add(a, 0.0, m2, 0.0)
                vh, vl = bp_add(qaph, qapl, m2, 0.0)
            th, tl = bp_mul(uh, ul, vh, vl)
            aah, aal = bp_div(nh, nl, th, tl)
            th, tl = bp_mul(aah, aal, dh, dl)
            th, tl = bp_add(1.0, 0.0, th, tl)
            if not in_range(th, tl):
                raise Declined("fraction")
            if abs(th + tl) < 1e-300:
                th, tl = 1e-300, 0.0
            dh, dl = bp_div(1.0, 0.0, th, tl)
            th, tl = bp_div(aah, aal, ch, cl)
            ch, cl = bp_add(1.0, 0.0, th, tl)
            if not in_range(ch, cl):
                raise Declined("fraction")
            if abs(ch + cl) < 1e-300:
                ch, cl = 1e-300, 0.0
            if p == 1:
                hh, hl = bp_mul(hh, hl, dh, dl)
                hh, hl = bp_mul(hh, hl, ch, cl)
                if not in_range(hh, hl):
                    raise Declined("fraction")
            else:
                delh, dell = bp_mul(dh, dl, ch, cl)
                if not in_range(delh, dell):
                    raise Declined("fraction")
                hh, hl = bp_mul(hh, hl, delh, dell)
                if not in_range(hh, hl):
                    raise Declined("fraction")
                th, tl = bp_add(delh, dell, -1.0, 0.0)
                if abs(th + tl) <= stop:
                    r = hh + hl
                    return r, hl - (r - hh)
    raise Declined("fraction did not settle")


def residual(u, sa, sb, match_lower, target):
    """The matched tail at U, computed directly in pair arithmetic, minus its
    target (or the target minus the upper tail), rounded to a Double."""
    STATS["evaluations"] += 1
    if not (2.0 ** -1022 <= u < 0.5):
        raise Declined("U not a normal Double below 1/2")
    yh, yl = RM.two_sum(1.0, -u)                       # 1 - U, exact
    lh, ll = RM.pair_log(u, 0.0)
    eh, el = RM.pair_mul(lh, ll, sa)
    lh, ll = RM.pair_log(yh, yl)
    th, tl = RM.pair_mul(lh, ll, sb)
    eh, el = bp_add(eh, el, th, tl)
    dh, dl = log_gamma_ratio(sa, sb)
    eh, el = bp_add(eh, el, dh, dl)
    fh, fl = pair_exp(eh, el)
    sh, sl = bp_sum(sa, sb)
    lower = match_lower or u < DIRECT_MIN
    if lower:
        qh, ql = bp_div(sb, 0.0, sh, sl)
        ch, cl = fraction_pair(sa, sb, u, 0.0)
    else:
        qh, ql = bp_div(sa, 0.0, sh, sl)
        ch, cl = fraction_pair(sb, sa, yh, yl)
    fh, fl = bp_mul(fh, fl, qh, ql)
    fh, fl = bp_mul(fh, fl, ch, cl)
    if match_lower:
        rh, rl = bp_add(fh, fl, -target, 0.0)
    elif lower:
        # the upper tail as the complement of the lower one, in pairs
        rh, rl = bp_add(target, 0.0, -1.0, 0.0)
        rh, rl = bp_add(rh, rl, fh, fl)
    else:
        rh, rl = bp_add(target, 0.0, -fh, -fl)
    return rh + rl
