"""#518: references at 100 digits for the Beta inverse, from the definitions.

At a binary64 probability p and binary64 shapes a, b:

    q        the root of I_q(a, b) = p, by Newton on mpmath's betainc at 100
             digits from a bracket, finished by bisection when Newton leaves it;
    sens     the relative change of q per unit in the last place of p:
             ulp(p) / (q * f(q)), f the Beta density;
    I(x)     the regularized incomplete beta at a binary64 x, at 100 digits.

mpmath only; nothing here reads the library.
"""
import math

import mpmath as mp

DPS = 100


def ulp(x):
    return math.ulp(x)


def forward(x, a, b):
    with mp.workdps(DPS):
        return mp.betainc(mp.mpf(a), mp.mpf(b), 0, mp.mpf(x), regularized=True)


def density(q, a, b):
    with mp.workdps(DPS):
        A, B = mp.mpf(a), mp.mpf(b)
        return mp.exp((A - 1) * mp.log(q) + (B - 1) * mp.log(1 - q) - mp.log(mp.beta(A, B)))


def quantile(p, a, b, guess=None):
    """q with I_q(a, b) = p, to about 90 digits."""
    with mp.workdps(DPS):
        A, B, P = mp.mpf(a), mp.mpf(b), mp.mpf(p)
        lo, hi = mp.mpf(0), mp.mpf(1)
        x = mp.mpf(guess) if guess is not None else mp.mpf("0.5")
        tol = mp.mpf(10) ** -(DPS - 10)
        for _ in range(400):
            fx = mp.betainc(A, B, 0, x, regularized=True) - P
            if fx < 0:
                lo = x
            else:
                hi = x
            if hi - lo <= tol * hi:
                break
            dens = density(x, a, b)
            new = x - fx / dens if dens > 0 else (lo + hi) / 2
            if not (lo < new < hi):
                new = (lo + hi) / 2
            if abs(new - x) <= tol * abs(x):
                x = new
                break
            x = new
        return x


def sensitivity(p, q, a, b):
    """Relative change of q per unit in the last place of p."""
    with mp.workdps(DPS):
        return float(mp.mpf(ulp(p)) / (q * density(q, a, b)))


def backward_ulps(x, p, a, b):
    """|I_x(a, b) - p| in units in the last place of p: the error of x seen from p."""
    with mp.workdps(DPS):
        return float(abs(forward(x, a, b) - mp.mpf(p)) / mp.mpf(ulp(p)))
