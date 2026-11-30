"""
#495: references for the incomplete beta at large integer shapes.

mp.betainc goes through a hypergeometric series that does not converge at
shapes near 1E8. For integer shapes the incomplete beta is a Binomial tail,

    I_x(a, b) = P(Bin(a + b - 1, x) >= a),

and the tail is summed term by term from its boundary outward, by the
recurrence of the mass, until a term no longer reaches the working precision.
No quadrature and no hypergeometric function is used; the method is that of
../audit_references.py, here returning the smaller tail itself, not one minus
the other.
"""
import mpmath as mp


def tails(x, a, b):
    """(I_x(a, b), 1 - I_x(a, b)) for integer a, b >= 1 and 0 < x < 1, at mpf x."""
    a, b = int(a), int(b)
    n = a + b - 1
    x = mp.mpf(x)
    y = 1 - x
    lg = mp.loggamma

    def mass(i):
        return mp.exp(lg(n + 1) - lg(i + 1) - lg(n - i + 1) + i * mp.log(x) + (n - i) * mp.log(y))

    stop = mp.mpf(10) ** -(mp.mp.dps + 5)
    if a > (n + 1) * x:                       # the boundary is above the mode: sum upward
        term = total = mass(a)
        i = a
        while i < n and term > total * stop:
            term = term * (n - i) / (i + 1) * x / y
            total += term
            i += 1
        return total, 1 - total
    term = total = mass(a - 1)                # otherwise sum the lower side downward
    i = a - 1
    while i > 0 and term > total * stop:
        term = term * i / (n - i + 1) * y / x
        total += term
        i -= 1
    return 1 - total, total


def lower(x, a, b):
    return tails(x, a, b)[0]


def upper(x, a, b):
    return tails(x, a, b)[1]


def quantile(p, a, b):
    """x with I_x(a, b) = p, by a root on the logarithm of the smaller tail."""
    p = mp.mpf(p)
    mean = mp.mpf(a) / (a + b)
    sd = mp.sqrt(mp.mpf(a) * b / (mp.mpf(a + b) ** 2 * (a + b + 1)))
    seed = mean + sd * mp.sqrt(2) * mp.erfinv(2 * p - 1)
    bracket = (seed - sd / 2, seed + sd / 2)
    if p <= mp.mpf(1) / 2:
        root = mp.findroot(lambda t: mp.log(lower(t, a, b)) - mp.log(p), bracket,
                           solver="illinois", tol=mp.mpf(10) ** -45)
        ok = abs(lower(root, a, b) / p - 1)
    else:
        root = mp.findroot(lambda t: mp.log(upper(t, a, b)) - mp.log(1 - p), bracket,
                           solver="illinois", tol=mp.mpf(10) ** -45)
        ok = abs(upper(root, a, b) / (1 - p) - 1)
    if ok > mp.mpf(10) ** -35:
        raise SystemExit(f"no quantile for p = {p}, shapes {a}, {b}")
    return root
