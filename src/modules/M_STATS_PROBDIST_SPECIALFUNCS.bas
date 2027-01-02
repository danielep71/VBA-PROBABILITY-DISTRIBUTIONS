Attribute VB_Name = "M_STATS_PROBDIST_SPECIALFUNCS"
Option Explicit
Option Private Module

'==============================================================================
' M_STATS_PROBDIST_SPECIALFUNCS
'------------------------------------------------------------------------------
' PURPOSE
'   Provides the log-gamma, log-beta, regularized incomplete beta and
'   regularized incomplete gamma functions, together with their inverses, and
'   the standard normal upper tail, as distribution-agnostic kernels with an
'   explicit success/failure contract.
'
' WHY THIS EXISTS
'   Every distribution outside the normal family reduces to one of two objects:
'   the regularized incomplete beta function I_x(a, b) and the regularized
'   incomplete gamma functions P(a, x) and Q(a, x). Student t, chi-square, F,
'   gamma, beta, Poisson, binomial and the negative binomial are all thin
'   wrappers around them. Isolating those objects here means the hard numerics
'   are written, tested and fixed exactly once.
'
'   The standard normal upper tail is here for the same reason. The normal
'   family needs it, and so does the large-df Student-t route (#34), both to
'   full relative precision; two copies would be two chances to disagree.
'
'   Every iterative routine here returns Boolean and reports non-convergence
'   through FailMsg. A continued fraction that hits its iteration cap and then
'   returns its partial sum as though nothing happened is the single most
'   dangerous thing a numerical library can do, because the caller has no way to
'   tell a converged answer from a wrong one.
'
' PUBLIC (PROJECT-SCOPED) SURFACE
'   Logarithmic gamma:
'     - PROB_LogGamma
'     - PROB_LogGammaDelta
'     - PROB_LogGammaHalfDiff
'     - PROB_LogBeta
'     - PROB_TryLogGamma1p
'
'   Validated envelopes:
'     - PROB_DENSITY_SHAPE_MAX
'
'   Positive-ratio dispatch (#13):
'     - PROB_PositiveRatioClass, PROB_ClassifyPositiveRatio
'     - PROB_PRS_CUTOFF_48BIT, PROB_PRS_CUTOFF_40BIT
'     - PROB_TryPositiveRatioTails, PROB_TryPositiveRatioLogPdf
'
'   Combinatorics:
'     - PROB_StirlingError
'     - PROB_LogChoose
'
'   Incomplete beta:
'     - PROB_TryBetaRegularized
'     - PROB_TryBetaContinuedFraction
'     - PROB_TryBetaLowerNearOne
'     - PROB_TryBetaInvRegularized
'
'   Incomplete gamma:
'     - PROB_TryGammaRoutedP
'     - PROB_TryGammaRoutedQ
'     - PROB_TryGammaRegularizedP
'     - PROB_TryGammaRegularizedQ
'     - PROB_TryGammaSeriesP
'     - PROB_TryGammaContinuedFractionQ
'     - PROB_TryGammaB64SeriesP
'     - PROB_TryGammaB64ContinuedFractionQ
'     - PROB_TryGammaInvP
'     - PROB_TryGammaInvPScaled
'     - PROB_TryGammaInvLogUnit
'
'   Standard normal upper tail (#72):
'     - PROB_NormalUpperTail
'
'   Stable log-density kernels (CR-P1-01 / CR-P1-02):
'     - PROB_TryDeviancePart      Loader deviance bd0(x, m)
'     - PROB_TryGammaLogPdf       cancellation-free Gamma log-density
'     - PROB_TryBetaLogPdf        cancellation-free Beta log-density
'
'     These exist because the literal log-density and incomplete-function
'     prefactor forms subtract two quantities of size shape*Log(shape), which
'     loses the result entirely at large shape. Four public densities and both
'     incomplete functions route through them, so a fix lands once rather than
'     six times. Prefer the two log-pdf helpers over calling the deviance
'     directly: they encapsulate the decomposition their callers need.
'
' ALGORITHM PROVENANCE
'   - PROB_StirlingError / PROB_LogChoose:
'       Catherine Loader, "Fast and Accurate Computation of Binomial
'       Probabilities" (2000). The Stirling error delta(N) is O(1/(12N)) and
'       so is computed to full relative accuracy at every N; assembling
'       Log C(N,K) from three small deltas avoids subtracting two log-gammas
'       of size N*Log(N). Public; the arrangement used by R's dbinom.
'   - PROB_LogGamma:
'       Lanczos approximation, g = 7, n = 9, with the reflection formula for
'       z < 0.5 and the LogGamma1p series route for small positive z. The
'       previous global claim (relative error below 6.1E-14 for z in
'       [1E-8, 1E+50]) is withdrawn; accuracy is now stated per regime by
'       the LogGamma.* contracts in benchmark/accuracy_contracts.csv, with
'       evidence in benchmark/loggamma_regimes_study. Public, published;
'       not proprietary.
'   - PROB_TryLogGamma1p:
'       Maclaurin series for Log(Gamma(1 + X)) on the small-X interior,
'       avoiding the 1 + X collapse of the general route. Contracts
'       LogGamma1p.small.scaled_abs and LogGamma1p.series_seam.scaled_abs;
'       evidence in benchmark/loggamma1p_study. Public, published.
'   - PROB_LogGammaHalfDiff:
'       Asymptotic expansion of Log(Gamma(z + 1/2)) - Log(Gamma(z)) for z >= 20,
'       direct difference below. The direct difference alone cancels: at z = 5E+5
'       it carries a relative error of 5.9E-11, because two numbers of size 6E+6
'       are being subtracted to produce a number of size 6. Standard result.
'   - PROB_TryBetaContinuedFraction:
'       Continued fraction evaluated by the modified Lentz method, in the
'       arrangement of Numerical Recipes (betacf).
'   - PROB_TryGammaRegularizedP / PROB_TryGammaRegularizedQ:
'       A scaled double-double pair (#26; frozen Excel port b8efaf3,
'       benchmark/gamma_cf_study): lower series below x = a + 1, with Q taken
'       from log P before rounding, and the continued fraction above. Where the
'       pair reaches its 100000-iteration cap, PROB_TryGammaSeriesP or
'       PROB_TryGammaContinuedFractionQ answers instead.
'   - PROB_TryGammaSeriesP / PROB_TryGammaContinuedFractionQ:
'       Series expansion for x < a + 1, continued fraction for the upper tail,
'       in the arrangement of Numerical Recipes (gser / gcf), in binary64.
'   - PROB_TryBetaInvRegularized:
'       Seed from the Carter / AS 109 normal approximation for a, b > 1, from
'       the leading series term otherwise; refined by Newton's method safeguarded
'       by bisection.
'   - PROB_TryGammaInvP:
'       Wilson-Hilferty seed refined by Newton's method safeguarded by bisection.
'   - PROB_NormalUpperTail:
'       A degree-(7, 7) rational approximation fitted in this repository by a
'       preregistered, deterministic procedure
'       (benchmark/normal_tail_study/derive_kernel.py) below Z = 3, and the
'       classical Laplace continued fraction for the Mills ratio at and above
'       it. No third-party coefficients are used.
'   Nothing here is a newly-invented algorithm; the Try contract, the (X, Y)
'   argument pair and the iteration budgets are the local contribution.
'
' DESIGN PRINCIPLES
'   - Every iterative routine returns Boolean. False means the answer is unknown,
'     not approximately known. On a False return the ByRef result is not
'     contractual and must not be read (CORE invariant I3).
'   - The incomplete beta takes BOTH X and Y = 1 - X. The caller supplies each
'     from a form that does not cancel, and the routine never re-derives one from
'     the other by subtraction. This is what makes Student t exact near zero and
'     what lets the F quantile reach 1E+34.
'   - The inverses always solve on whichever of the two tails is the smaller, so
'     that the quantity being driven to a target retains full relative precision.
'   - Kernels do not validate their callers' domains and do not write Status.
'     Each states its PRECONDITION and trusts it.
'
' NOTES
'   - Iteration budgets are generous because the cost is paid only in the rare
'     large-parameter case. The two kernels scale quite differently, which is why
'     one shared budget is not the same constraint for both:
'
'       incomplete gamma series   about 7 * Sqr(df) terms at its worst point
'                                 (x = a), drifting slowly downward with df
'       incomplete beta CF        well under 1 * Sqr(df) iterations, and the
'                                 ratio FALLS with df (about 0.9 at 1E4,
'                                 0.2 at 1E8) - it is far cheaper than the series
'
'     Typical degrees of freedom below 100 converge in a few dozen iterations.
'     The gamma series is therefore the binding kernel: it exhausts a 100000
'     budget while the beta CF is still in the low thousands. The scaled
'     double-double pair behind the public P and Q (#26) stops more tightly and
'     needs about 1.5 times the series' terms, so it reaches its own 100000 cap
'     first (near x = a from a of about 1.07E8, where the series still converges
'     to about 1.9E8); the public P and Q then fall back to the series. Since
'     #314 the binary64 route answers first wherever its tail can be trusted
'     (PROB_TryGammaRoutedP and _Q), and the pair is what it delegates to.
'
'     THE REACHABLE RANGES ARE NOT RESTATED HERE. They follow from the budgets
'     above and the Sqr(df) growth rule, they differ between the two kernels, and
'     they have moved as measurement improved - the beta range in particular after
'     the CR-P1-02 prefactor repair. They are measured in benchmark/cdf_large_shape
'     rather than asserted in prose, which is where the previous figures in this
'     note drifted out of step with the code.
'
'     These convergence ranges are narrower than the representational validation
'     bound (PROB_PARAMETER_MAGNITUDE_GUARD): a parameter between a kernel's
'     convergence range and that bound is accepted by validation, attempted, and
'     then returns a clean parameter-named non-convergence error rather than a
'     wrong answer. The boundary is not a hard cliff because it depends on the
'     companion arguments, so it is documented and measured rather than enforced.
'
'     Reachability is also distinct from ACCURACY: a kernel can converge and
'     still be outside its measured accuracy envelope. The distribution modules
'     enforce that separately through PROB_*_MAX_DF and PROB_DENSITY_SHAPE_MAX.
'   - PROB_LogGamma is recursive through its reflection branch, exactly once.
'==============================================================================

'==============================================================================
' PRIVATE CONSTANTS
'==============================================================================

Private Const PROB_BETA_MAX_ITER       As Long = 100000   'Lentz iterations, incomplete beta
Private Const PROB_GAMMA_MAX_ITER      As Long = 100000   'Series / Lentz iterations, incomplete gamma
Private Const PROB_GAMMA_FAST_FLOOR    As Double = 1E-290  'Routed P/Q: a directly returned binary64 tail must be at least this (#314)
Private Const PROB_GAMMA_FAST_LOWER_MAX As Double = 0.9    'Routed Q below the seam: 1 - series while the series is at most this (#314)
Private Const PROB_GAMMA_FAST_UPPER_MAX As Double = 0.5    'Routed P/Q from the seam: the continued fraction is trusted up to this (#314)
Private Const PROB_GAMMA_FAST_MAX_SHAPE As Double = 1E+15  'Routed P/Q: above this shape the binary64 deviance loses accuracy near X = A, and the kernel answers (#314, Addendum 2)
Private Const PROB_GAMMAINV_LOG_CROSSOVER As Double = -40# 'Gamma inverse: at or below this unit log-quantile the quantile is formed in log space at the final scale (#14)
Private Const PROB_GAMMAINV_FAST_MIN_SHAPE As Double = 0.01 'Gamma inverse: the routed tails serve from this shape; below it the quantile amplifies their error by about 1 / A (#314)
'The ascending gamma series stops at machine epsilon rather than the shared
'PROB_NUM_EPS (3E-14). Measured: the tighter criterion buys about 145x accuracy
'(A = 1E6: 4.1E-12 -> 2.9E-14) for about 11% more terms, and it does NOT move
'the reachability edge - at the chi-square cap df 1E8 the series needs 41095
'terms at 3E-14 and 45946 here, both far inside PROB_GAMMA_MAX_ITER. The two
'continued fractions gain nothing from the same change (the beta CF is limited
'elsewhere and is unchanged above A = 1E6), so they keep PROB_NUM_EPS.
'Since #314 the public P and Q try the binary64 route first; where it declines
'they delegate to the scaled double-double pair (#26). The pair's
'series stops at 2^-68 and needs about 1.5 times these terms (67921 at df 1E8),
'still inside its own 100000 cap; this series answers where the pair is not.
Private Const PROB_GAMMA_SERIES_EPS    As Double = PROB_MACH_EPS 'Stop for the ascending gamma series only; see the note above
Private Const PROB_INV_MAX_ITER        As Long = 200      'Safeguarded Newton iterations
Private Const PROB_BETAINV_FAST_ITER   As Long = 60       'Beta inverse: binary64 Newton iterations before the pair loop takes over (#359)
Private Const PROB_BETAINV_FAST_EPS    As Double = 8.9E-16 'Beta inverse: stop of the binary64 fraction inside the Newton loop; admits a last change of up to 4 * 2^-52 (#359)
Private Const PROB_BETAINV_POLISH_STOP As Long = 64       'Beta inverse polish: the pair fraction stops within 2^-64 of one (#518)
Private Const PROB_BETAINV_POLISH_SPAN As Double = 65536#  'Beta inverse polish: a Newton step of at most this many Doubles ends it (#518)
Private Const PROB_BETAINV_DIRECT_MIN  As Double = 0.015625 'Beta inverse: the matched tail is forced only where U and 1 - U are at least this (#518)
Private Const PROB_BETAINV_REORIENT_ITER As Long = 8      'Beta inverse: Newton steps that re-solve the small member after the old routine (#361)
Private Const PROB_BETA_TAIL_BY_MEAN   As Long = 0        'PROB_TryBetaTailsPair: the tail computed directly is chosen by the mean
Private Const PROB_BETA_TAIL_LOWER     As Long = 1        'PROB_TryBetaTailsPair: the lower tail is computed directly (#518)
Private Const PROB_BETA_TAIL_UPPER     As Long = 2        'PROB_TryBetaTailsPair: the upper tail is computed directly (#518)
Private Const PROB_BD0_MAX_ITER         As Long = 1000     'Loader deviance series iteration guard
Private Const PROB_BD0_RATIO_MIN        As Double = 1E-100 'Smallest deviance argument whose ratio is formed directly (#175)
Private Const PROB_BD0_RATIO_MAX        As Double = 1E+100 'Largest deviance argument whose ratio is formed directly (#175)
Private Const PROB_BP_LOG_TWO_HIGH      As Double = 0.693147180559945 + 3.33066907387547E-16 'Log(2), the Double nearest to it, from two 15-digit literals (#498)
Private Const PROB_BP_LOG_TWO_LOW       As Double = 2.3190468138463E-17 'Log(2) minus PROB_BP_LOG_TWO_HIGH (#498)
Private Const PROB_BP_ATANH_MAX_TERMS   As Long = 80       'Terms allowed to the pair logarithm of a ratio; about 22 are used (#498)
Private Const PROB_BP_ATANH_STOP        As Double = 1E-34  'A series term at most this share of the sum ends the pair logarithm (#498)
Private Const PROB_BLP_TINY_PRODUCT As Double = 1E-300 'Below this the N*X / N*Y deviance argument is formed in log space to preserve the caller''s stable logs

'Positive-ratio dispatch cutoffs for ICR-P1-01A (#13). Both derive from
'PROB_MIN_NORMAL by exact division by a power of two, so no subnormal literal
'is ever parsed: a VBA source literal cannot be relied on to denote one, and
'this study has already been bitten by a hand-written constant that was one
'ULP wrong.
'
'The comparison is STRICT less-than, and that is load-bearing. / 16# is
'2 ^ -1026, so the largest 48-significand-bit subnormal routes to the log path
'and the smallest 49-bit value does not; / 4096# is 2 ^ -1034 and reproduces
'the 40-bit Gamma cumulative boundary the same way. Both boundaries were
'confirmed on an independent, preregistered holdout - see
'benchmark/positive_ratio_subnormal/HOLDOUT_DESIGN.md.
'
'IN PRODUCTION the two densities use the 48-bit cutoff. The two cumulatives
'use the 40-bit cutoff, and only where the transform rounded: the direct
'path is accurate to a few 1E-15 for the argument it receives, far inside
'the recovery's 1E-13, so retained bits alone do not decide. That rule is Amendment 1,
'registered and confirmed on a second holdout; see AMENDMENT_1.md and
'AMENDMENT_1_RESULT.md in benchmark/positive_ratio_subnormal.
Public Const PROB_PRS_CUTOFF_48BIT As Double = PROB_MIN_NORMAL / 16#       'Gamma/ChiSquare density
Public Const PROB_PRS_CUTOFF_40BIT As Double = PROB_MIN_NORMAL / 4096#     'Gamma/ChiSquare cumulative, rounded transform only
Private Const PROB_PRS_LOG_RATIO_MAX As Double = -700#   'Recovery kernels refuse a log ratio at or above this; every dispatched ratio is below 2 ^ -1026, whose logarithm is about -711.2
Private Const PROB_PRS_TAIL_SHAPE_MAX As Double = 4#     'Above this shape the recovered lower tail is exactly zero: Shape * LogRatio < -2800 and LogGamma(1 + Shape) > 0

'Classification of a standardized argument for positive-ratio dispatch.
'
'THREE STATES, NOT A CUTOFF COMPARISON. Hard underflow is tested
'independently of the cutoff and is NOT the bottom of the precision scale:
'a stored zero carries no information at all, whereas a positive subnormal
'carries some. Phase A established that distinction, and collapsing it into
'StandardX <= Cutoff would erase it - which is why this is an Enum and not
'a Boolean. The first Enum in this project; the alternative was a Boolean
'that a later refactor could not have been stopped from conflating.
Public Enum PROB_PositiveRatioClass
    PROB_PRC_DIRECT = 0                'Existing path; nothing was lost
    PROB_PRC_PRECISION_RECOVERY = 1    'Positive subnormal below the cutoff
    PROB_PRC_HARD_UNDERFLOW = 2        'Positive ratio stored as zero
End Enum
Private Const PROB_IBETA_LOADER_MIN_SHAPE As Double = 1000# 'A + B at or above which the incomplete-beta factor always uses the Loader decomposition (measured; benchmark/cdf_large_shape). Below it, PROB_IBetaUsesLoader takes it when both shapes are at least PROB_IBETA_LOADER_MIN_EACH
Private Const PROB_IBETA_LOADER_MIN_EACH As Double = 0.5 'Both shapes at or above which the incomplete-beta factor uses the Loader decomposition at any A + B (#175)
Private Const PROB_IBETA_PAIR_MIN_SHAPE As Double = 100000# 'A + B at or above which the incomplete beta takes its arguments, its factor and its fraction as pairs of Doubles (#495)
Private Const PROB_IBETA_LAMBDA_MIN_SHAPE As Double = 100# 'A + B at or above which the incomplete beta takes the careful factor and the fraction in lambda at any logarithm of the factor (#626)
Private Const PROB_IBETA_PAIR_MIN_LOG As Double = 100# 'Absolute logarithm of the incomplete-beta factor from which that factor is a pair of Doubles, at any A + B (#626)
Private Const PROB_IBETA_SERIES_LIMIT As Double = 0.5 'Scaled difference below which the careful factor takes its deviance from the series (#626)
Private Const PROB_IBETA_LAMBDA_STOP As Double = 0.000000000000001 'Relative change of the value at which the fraction in lambda stops (#626)
Private Const PROB_IBETA_SCALE_BITS As Double = 192# 'Binary exponent of PROB_IBETA_SCALE (#626)
Private Const PROB_IBETA_SCALE As Double = 281474976710656# * 281474976710656# * 281474976710656# * 281474976710656# '2 to the 192, exactly: one scaling step of an argument below the range of the pair logarithm (#626)
Public Const PROB_PAIR_GATE_LOG As Double = 60# 'Absolute logarithm of a mass or density from which its pair route answers (#513)
Public Const PROB_PAIR_GATE_SHAPE As Double = 10000# 'Shape from which the Binomial, Negative Binomial and Hypergeometric masses and the Beta density take their pair route (#513)
Public Const PROB_PAIR_GATE_SHAPE_SMALL As Double = 1000# 'Shape from which the F, Gamma and Chi-square densities take their pair route (#513)
Public Const PROB_DENSITY_SHAPE_MAX As Double = 1E+20 'Validated large-shape density envelope (Gamma/Chi-square/Beta/F); measured, benchmark/density_large_shape
Private Const PROB_HALF_DIFF_CUTOFF    As Double = 20#    'Z at or above which the asymptotic half-difference wins
Private Const PROB_LOGBETA_STABLE_RATIO As Double = 0.1     'Small/Large below this uses the stable LogGamma difference (validated by the committed seam study and independent holdout)
Private Const PROB_BETAINV_ROUNDTRIP_TOL As Double = 0.000001    'Forward-probability residual above which no representable interior quantile exists (worst legitimate measured residual is 3.9E-10)

'Lanczos g = 7, n = 9 series coefficients. SINGLE SOURCE OF TRUTH shared by
'PROB_LogGamma and PROB_LogGammaDelta, which must evaluate the identical series.
Private Const PROB_LANCZOS_G  As Double = 7#
Private Const PROB_LANCZOS_P0 As Double = 0.99999999999981
Private Const PROB_LANCZOS_P1 As Double = 676.520368121885
Private Const PROB_LANCZOS_P2 As Double = -1259.1392167224
Private Const PROB_LANCZOS_P3 As Double = 771.323428777653
Private Const PROB_LANCZOS_P4 As Double = -176.615029162141
Private Const PROB_LANCZOS_P5 As Double = 12.5073432786869
Private Const PROB_LANCZOS_P6 As Double = -0.13857109526572
Private Const PROB_LANCZOS_P7 As Double = 9.98436957801957E-06
Private Const PROB_LANCZOS_P8 As Double = 1.50563273514931E-07

'Maclaurin coefficients of Log(Gamma(1 + X)) about X = 0:
'
'    Log(Gamma(1 + X)) = -EulerGamma * X
'                        + Sum(k = 2..) (-1)^k * Zeta(k) * X^k / k
'
'C1 is -EulerGamma; Ck is (-1)^k * Zeta(k) / k. Fixed table, never evaluated
'at run time. Twenty-six terms hold the series at the arithmetic rounding
'floor throughout the retained interval; see PROB_TryLogGamma1p.
Private Const PROB_LG1P_SERIES_MAX As Double = 0.25   'Measured series/Lanczos seam
'C1 is written as a split expression rather than a fifteen-digit literal. It
'dominates the scaled-error floor and is the one coefficient that survives
'division by Shape in the scaled Gamma inverse, so a single ulp here is worth
'more than it is anywhere else in the table. The sum below is the exactly
'rounded Double for -0.5772156649015329; the fifteen-digit form is 8 ulps away
'and raises the scaled-error floor. Same pattern as PROB_DS_MAX_EXACT_INTEGER.
Private Const PROB_LG1P_C1  As Double = _
    -0.577215664901532 - 8.88178419700125E-16
Private Const PROB_LG1P_C2  As Double = 0.822467033424113
Private Const PROB_LG1P_C3  As Double = -0.400685634386531
Private Const PROB_LG1P_C4  As Double = 0.270580808427785
Private Const PROB_LG1P_C5  As Double = -0.207385551028674
Private Const PROB_LG1P_C6  As Double = 0.169557176997408
Private Const PROB_LG1P_C7  As Double = -0.144049896768846
Private Const PROB_LG1P_C8  As Double = 0.125509669524743
Private Const PROB_LG1P_C9  As Double = -0.111334265869565
Private Const PROB_LG1P_C10 As Double = 0.100099457512782
Private Const PROB_LG1P_C11 As Double = -0.090954017145829
Private Const PROB_LG1P_C12 As Double = 0.083353840546109
Private Const PROB_LG1P_C13 As Double = -7.69325164113522E-02
Private Const PROB_LG1P_C14 As Double = 7.14329462953613E-02
Private Const PROB_LG1P_C15 As Double = -6.66687058824205E-02
Private Const PROB_LG1P_C16 As Double = 0.062500955141213
Private Const PROB_LG1P_C17 As Double = -5.88239786586846E-02
Private Const PROB_LG1P_C18 As Double = 5.55557676274036E-02
Private Const PROB_LG1P_C19 As Double = -5.26316793796167E-02
Private Const PROB_LG1P_C20 As Double = 5.00000476981017E-02
Private Const PROB_LG1P_C21 As Double = -4.76190703301422E-02
Private Const PROB_LG1P_C22 As Double = 4.54545562932047E-02
Private Const PROB_LG1P_C23 As Double = -4.34782660530403E-02
Private Const PROB_LG1P_C24 As Double = 4.16666691503412E-02
Private Const PROB_LG1P_C25 As Double = -4.00000011921401E-02
Private Const PROB_LG1P_C26 As Double = 3.84615390346752E-02

'Standard normal upper tail (#72). Every value below is fixed by the
'preregistered study in benchmark/normal_tail_study, which records each one
'to 40 digits in kernel_coefficients.json. A constant that a 15-digit literal
'cannot hold is written as the sum of two such literals, and that sum is the
'correctly rounded Double; test_vba_kernel_source.py checks every pair against
'the study. Do not retype, round or "tidy" these values.
'
'P and D are the numerator and denominator of the degree-(7, 7) rational
'approximation to Q(Z) * Exp(Z ^ 2 / 2) on 0 <= Z < 3, with D(0) = 1. Every
'coefficient except P7 is positive; P7 is -2.5E-10, and its whole effect on
'[0, 3] is a cancellation factor of 1 + 1.5E-7 (Amendment 1 of the study).
Private Const PROB_NT_P0 As Double = 0.5
Private Const PROB_NT_P1 As Double = 0.480184367590059 - 3.88578058618805E-16
Private Const PROB_NT_P2 As Double = 0.23576729183073 + 3.33066907387547E-16
Private Const PROB_NT_P3 As Double = 6.89088968314517E-02
Private Const PROB_NT_P4 As Double = 1.24964409031359E-02 + 4.16333634234434E-17
Private Const PROB_NT_P5 As Double = 1.31859652187628E-03 + 1.0842021724855E-18
Private Const PROB_NT_P6 As Double = 6.34118830319193E-05 + 1.35525271560688E-20
Private Const PROB_NT_P7 As Double = -2.54113287998232E-10 + 1.55096364853693E-25
Private Const PROB_NT_D1 As Double = 1.75825329598299 - 4.88498130835069E-15
Private Const PROB_NT_D2 As Double = 1.37441774250694 + 4.44089209850063E-16
Private Const PROB_NT_D3 As Double = 0.621279362780297 - 3.33066907387547E-16
Private Const PROB_NT_D4 As Double = 0.176120941664172 - 3.60822483003176E-16
Private Const PROB_NT_D5 As Double = 3.14745662345996E-02 + 3.46944695195361E-17
Private Const PROB_NT_D6 As Double = 3.30581981247468E-03
Private Const PROB_NT_D7 As Double = 1.58922498110447E-04 - 2.71050543121376E-19

Private Const PROB_NT_INV_SQRT_TWO_PI As Double = _
    0.398942280401433 - 2.77555756156289E-16
Private Const PROB_NT_SPLIT        As Double = 3#     'Rational below, continued fraction at and above
Private Const PROB_NT_CF_LEVELS    As Long = 60       'Laplace continued-fraction depth; truncation 2.0E-18 at Z = 3
Private Const PROB_NT_UNDERFLOW_Z  As Double = 38.5   'At approximately 38.49 the one-sided tail rounds to zero in Double


'==============================================================================
' LOGARITHMIC GAMMA
'==============================================================================

' BEGIN public Gamma bit types
Private Type PROB_DD_Number
    Value As Double
End Type
Private Type PROB_DD_Words
    Low As Long
    High As Long
End Type
' END public Gamma bit types

Public Function PROB_LogGamma( _
    ByVal Z As Double) _
    As Double
'
'==============================================================================
' PROB_LogGamma
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(Gamma(Z)) using the Lanczos approximation.
'
' PRECONDITION
'   Z > 0. Z = 0 raises a division/log error; Z < 0 is not supported. Callers in
'   this project validate strictly positive parameters before arriving here.
'
' ACCURACY
'   Held to the LogGamma.small_positive, LogGamma.near_zero and LogGamma.general
'   contracts in benchmark/accuracy_contracts.csv (evidence:
'   benchmark/loggamma_regimes_study). The former claim, relative error below
'   6.1E-14 across Z in [1E-8, 1E+50], was withdrawn as a global statement for
'   two reasons measured in that study:
'
'     - Log(Gamma(Z)) is zero at Z = 1 and Z = 2, so a single global RELATIVE
'       contract is ill-conditioned by construction. Relative error reaches
'       9.3E-14 near Z = 1.75, which is only about 7.9E-15 of absolute error on
'       a value of magnitude 0.084.
'     - The reflection path was genuinely defective for subnormal Z, reaching
'       6.2E-05 relative at the smallest positive Double. That defect is
'       corrected by the small-positive branch below.
'
'   The replacement is a set of regime-aware contracts keyed on absolute error
'   in the logarithm, which is the quantity downstream callers actually
'   propagate: the relative error of Exp(v) is approximately the absolute error
'   of v. Thresholds are frozen from the Phase 1 main grid and holdout.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE CONSTANTS
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim X                   As Double          'Lanczos series accumulator
    Dim T                   As Double          'Lanczos shifted variable
    Dim Zm1                 As Double          'Z - 1

'------------------------------------------------------------------------------
' SMALL POSITIVE ARGUMENT
'------------------------------------------------------------------------------
    'Use Gamma(Z) = Gamma(1 + Z) / Z. This keeps the first-order -EulerGamma * Z
    'term, which the reflection route below loses, and it never forms
    'Sin(PROB_PI * Z) at an argument that has entered the subnormal range.
    'Measured in benchmark/loggamma_regimes_study: at the smallest positive Double
    'the reflection route reaches 6.2E-05 relative; this route is held to
    'LogGamma.small_positive.log_abs. The series helper is called directly
    'rather than through PROB_TryLogGamma1p, because the branch condition
    'already establishes the helper's precondition and a Double-returning kernel
    'has no channel to report a failure that cannot happen.
        If Z <= PROB_LG1P_SERIES_MAX Then
            PROB_LogGamma = PROB_LogGamma1pSeries(Z) - Log(Z)
            Exit Function
        End If

'------------------------------------------------------------------------------
' REFLECTION FORMULA
'------------------------------------------------------------------------------
    'Use the reflection formula on the remaining small-positive interval. The
    'measured crossover is the series seam: below it the branch above wins by an
    'order of magnitude, above it the reflection wins by about two.
        If Z < 0.5 Then
            PROB_LogGamma = _
                Log(PROB_PI) - Log(Sin(PROB_PI * Z)) - PROB_LogGamma(1# - Z)
            Exit Function
        End If

'------------------------------------------------------------------------------
' LANCZOS APPROXIMATION
'------------------------------------------------------------------------------
    'Shift Z
        Zm1 = Z - 1#

    'Compute the Lanczos series
        X = PROB_LANCZOS_P0
        X = X + PROB_LANCZOS_P1 / (Zm1 + 1#)
        X = X + PROB_LANCZOS_P2 / (Zm1 + 2#)
        X = X + PROB_LANCZOS_P3 / (Zm1 + 3#)
        X = X + PROB_LANCZOS_P4 / (Zm1 + 4#)
        X = X + PROB_LANCZOS_P5 / (Zm1 + 5#)
        X = X + PROB_LANCZOS_P6 / (Zm1 + 6#)
        X = X + PROB_LANCZOS_P7 / (Zm1 + 7#)
        X = X + PROB_LANCZOS_P8 / (Zm1 + 8#)

    'Compute the shifted argument
        T = Zm1 + PROB_LANCZOS_G + 0.5

'------------------------------------------------------------------------------
' RETURN RESULT
'------------------------------------------------------------------------------
    'Return log-gamma
        PROB_LogGamma = _
            PROB_HALF_LOG_TWO_PI + _
            (Zm1 + 0.5) * Log(T) - _
            T + _
            Log(X)
End Function

Public Function PROB_TryLogGamma1p( _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryLogGamma1p
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(Gamma(1 + X)) for X >= 0 without ever forming 1 + X.
'
' WHY THIS EXISTS
'   The obvious spelling, PROB_LogGamma(1# + X), silently destroys the answer for
'   small X. In binary64, 1# + X rounds to exactly 1 for every X below 2^-53
'   (about 1.11E-16), so the first-order term -EulerGamma * X is lost outright
'   and the result collapses to zero. The loss is not confined to that boundary:
'   it is already worth a factor of four at X = 1E-14 and grows without limit as
'   X falls. Callers that divide the result by X inherit the whole error, so a
'   lost increment becomes a lost quantile. This kernel is provided for such
'   callers: PROB_TryPositiveRatioTails and, since #14, the log-space Gamma
'   quantile of PROB_TryGammaInvLogUnit. It evaluates the Maclaurin series
'   in X directly, so the increment is never asked to survive an addition to
'   one.
'
' METHOD
'   For X at or below PROB_LG1P_SERIES_MAX the fixed Maclaurin table is summed by
'   Horner. The interval and the term count were chosen together from measured
'   error envelopes, not from the theoretical radius of convergence: twenty-six
'   terms hold the series at its arithmetic rounding floor across the whole
'   retained interval, and the seam sits where the series is still roughly two
'   orders of magnitude better than the Lanczos route it hands over to.
'   Above the seam, 1# + X preserves the increment and PROB_LogGamma is used.
'
' RECURSION SAFETY
'   PROB_LogGamma does not call this routine; both share the leaf
'   PROB_LogGamma1pSeries. This routine delegates to PROB_LogGamma only when X
'   exceeds the series crossover, with argument 1 + X > 1.25, which takes the
'   Lanczos branch and cannot re-enter the small-Z route.
'
' INPUTS
'   X         Increment above one. Must be finite and non-negative.
'   Result    Receives Log(Gamma(1 + X)) on success.
'   FailMsg   Receives a diagnostic on failure.
'
' RETURNS
'   Boolean
'     TRUE  => Result holds Log(Gamma(1 + X)).
'     FALSE => FailMsg holds a diagnostic; Result is not contractual.
'
' ACCURACY
'   The contract metric is the SCALED absolute error,
'
'       Abs(Result - Reference) / X
'
'   because the scaled Gamma inverse it is built for divides this result by X
'   (#14). Ordinary absolute error would look flattering and prove nothing
'   about that caller.
'
'   Scaled absolute error is held to LogGamma1p.small.scaled_abs in
'   benchmark/accuracy_contracts.csv (evidence: benchmark/loggamma1p_study). The
'   floor is the rounding of the final Acc * X, not the series truncation or the
'   coefficient literals.
'
' LIMITATION - SUBNORMAL RESULT
'   Below X = 3.9E-308 the product EulerGamma * X is itself subnormal, so the
'   returned Double cannot resolve it. Scaled error then degrades as 2^-1075 / X,
'   reaching 1.3E-14 at X = 1E-310, 1.4E-04 at X = 1E-320 and 4.2E-01 at the
'   smallest positive subnormal. This is a binary64 representability limit of the
'   OUTPUT, not a defect in the series: no evaluation order can place a value on
'   a grid that has no point near it. Callers requiring a scaled contract must
'   restrict X to the normal-result range.
'
' DEPENDENCIES
'   - PROB_IsFinite
'   - PROB_LogGamma
'==============================================================================
'
'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a non-finite increment
        If Not PROB_IsFinite(X) Then
            FailMsg = "Log-gamma increment must be a finite number"
            Exit Function
        End If

    'Reject a negative increment; this kernel covers the right of X = 0 only
        If X < 0# Then
            FailMsg = "Log-gamma increment must be non-negative"
            Exit Function
        End If

'------------------------------------------------------------------------------
' HANDLE THE EXACT ORIGIN
'------------------------------------------------------------------------------
    'Gamma(1) is one, so the logarithm is exactly zero
        If X = 0# Then
            Result = 0#
            PROB_TryLogGamma1p = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' HAND OVER ABOVE THE MEASURED SEAM
'------------------------------------------------------------------------------
    'Above the seam the increment survives the addition, so use the Lanczos route.
    'The delegated argument is 1 + X > 1, so this cannot re-enter the
    'small-positive PROB_LogGamma branch; see RECURSION SAFETY above.
        If X > PROB_LG1P_SERIES_MAX Then
            Result = PROB_LogGamma(1# + X)
            PROB_TryLogGamma1p = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' SUM THE MACLAURIN SERIES
'------------------------------------------------------------------------------
    'The branch above has established the helper's precondition
        Result = PROB_LogGamma1pSeries(X)

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report success
        PROB_TryLogGamma1p = True
End Function

Private Function PROB_LogGamma1pSeries( _
    ByVal X As Double) _
    As Double
'
'==============================================================================
' PROB_LogGamma1pSeries
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates Log(Gamma(1 + X)) through the fixed Maclaurin polynomial.
'
' PRECONDITION
'   0 <= X <= PROB_LG1P_SERIES_MAX. No validation is performed here.
'
' WHY THIS IS SEPARATE AND NON-TRY
'   Two callers need the polynomial and neither needs a failure channel.
'   PROB_TryLogGamma1p owns validation and dispatch, and calls this only after
'   the precondition holds. PROB_LogGamma returns a Double and so has no way to
'   report a failure; raising one would propagate through the public K_STATS_
'   wrappers and surface as #VALUE!, turning an internal invariant violation
'   into a user-visible error classification. Keeping the polynomial free of a
'   failure channel makes the impossible case impossible to express.
'
' TERMINATION
'   This helper calls nothing. It is the leaf that breaks what would otherwise
'   look like a cycle between PROB_LogGamma and PROB_TryLogGamma1p:
'
'     PROB_LogGamma(Z <= 0.25)      -> this helper                  (leaf)
'     PROB_TryLogGamma1p(X <= 0.25) -> this helper                  (leaf)
'     PROB_TryLogGamma1p(X > 0.25)  -> PROB_LogGamma(1 + X), 1 + X > 1.25,
'                                      which takes the Lanczos branch and can
'                                      never re-enter the small-Z route.
'
' ACCURACY
'   Scaled absolute error, Abs(Result - Reference) / X, is held to
'   LogGamma1p.small.scaled_abs in benchmark/accuracy_contracts.csv; see
'   PROB_TryLogGamma1p and benchmark/loggamma1p_study.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Acc                 As Double          'Horner accumulator

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Preconditions belong to the caller and are deliberately NOT re-checked here.
    'Both call sites establish them in the branch condition that selects this
    'helper, and a Double-returning routine has no channel through which to
    'report a violation. Outside the stated interval the polynomial simply
    'returns a truncated series value, which is why the interval is a
    'precondition rather than a guard.

    'Accumulate from the highest retained term downward
        Acc = PROB_LG1P_C26
        Acc = Acc * X + PROB_LG1P_C25
        Acc = Acc * X + PROB_LG1P_C24
        Acc = Acc * X + PROB_LG1P_C23
        Acc = Acc * X + PROB_LG1P_C22
        Acc = Acc * X + PROB_LG1P_C21
        Acc = Acc * X + PROB_LG1P_C20
        Acc = Acc * X + PROB_LG1P_C19
        Acc = Acc * X + PROB_LG1P_C18
        Acc = Acc * X + PROB_LG1P_C17
        Acc = Acc * X + PROB_LG1P_C16
        Acc = Acc * X + PROB_LG1P_C15
        Acc = Acc * X + PROB_LG1P_C14
        Acc = Acc * X + PROB_LG1P_C13
        Acc = Acc * X + PROB_LG1P_C12
        Acc = Acc * X + PROB_LG1P_C11
        Acc = Acc * X + PROB_LG1P_C10
        Acc = Acc * X + PROB_LG1P_C9
        Acc = Acc * X + PROB_LG1P_C8
        Acc = Acc * X + PROB_LG1P_C7
        Acc = Acc * X + PROB_LG1P_C6
        Acc = Acc * X + PROB_LG1P_C5
        Acc = Acc * X + PROB_LG1P_C4
        Acc = Acc * X + PROB_LG1P_C3
        Acc = Acc * X + PROB_LG1P_C2
        Acc = Acc * X + PROB_LG1P_C1

    'The final multiplication carries the leading X factor
        PROB_LogGamma1pSeries = Acc * X
End Function

Public Function PROB_LogGammaHalfDiff( _
    ByVal Z As Double) _
    As Double
'
'==============================================================================
' PROB_LogGammaHalfDiff
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(Gamma(Z + 1/2)) - Log(Gamma(Z)) without cancellation.
'
' PRECONDITION
'   Z > 0.
'
' WHY THIS EXISTS
'   This difference appears in the Student t density (with Z = df/2) and in
'   Log(Beta(Z, 1/2)). Formed as a literal subtraction it cancels catastrophically
'   for large Z: at Z = 5E+5 the two log-gammas are each about 6.1E+6 and the
'   answer is about 6.6, so about six of the sixteen available digits are lost.
'   The asymptotic expansion computes the difference directly.
'
' ACCURACY
'   Relative error at or below 2E-14 across the tested range (Z > 0), measured
'   against a 50-digit mpmath reference; typically near machine epsilon, with the
'   worst case near Z = 1.6. The direct-difference branch is used only where it
'   is accurate.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim W                   As Double          '1 / Z
    Dim W2                  As Double          'W squared

'------------------------------------------------------------------------------
' DIRECT DIFFERENCE FOR SMALL Z
'------------------------------------------------------------------------------
    'Below the cutoff the subtraction is harmless and the asymptotic is not yet
    'converged
        If Z < PROB_HALF_DIFF_CUTOFF Then
            PROB_LogGammaHalfDiff = PROB_LogGamma(Z + 0.5) - PROB_LogGamma(Z)
            Exit Function
        End If

'------------------------------------------------------------------------------
' ASYMPTOTIC EXPANSION
'------------------------------------------------------------------------------
    'Compute the expansion variable
        W = 1# / Z
        W2 = W * W

    'Return 0.5*Log(Z) - 1/(8Z) + 1/(192 Z^3) - 1/(640 Z^5) + 17/(14336 Z^7)
        PROB_LogGammaHalfDiff = _
            0.5 * Log(Z) - _
            W / 8# + _
            W * W2 / 192# - _
            W * W2 * W2 / 640# + _
            17# * W * W2 * W2 * W2 / 14336#
End Function

Public Function PROB_LogGammaDelta( _
    ByVal LargeArg As Double, _
    ByVal Increment As Double) _
    As Double
'
'==============================================================================
' PROB_LogGammaDelta
'------------------------------------------------------------------------------
' PURPOSE
'   Returns LogGamma(LargeArg + Increment) - LogGamma(LargeArg) as one stable
'   expression, so the two large LogGamma values are never formed and subtracted.
'   Isolating the increment this way avoids the catastrophic cancellation that
'   otherwise wrecks Log(Beta) for unbalanced arguments.
'
' PRECONDITION
'   LargeArg >= 1 and Increment > 0. Intended for Increment <= LargeArg (the
'   unbalanced Beta regime). Accuracy is highest when Increment / LargeArg is
'   small; toward the balanced regime the caller should use the direct
'   three-log-gamma identity instead.
'
' METHOD
'   With the same Lanczos g = 7, n = 9 series A(z) used by PROB_LogGamma and
'   T = LargeArg + g - 1/2:
'
'       LogGamma(z+s) - LogGamma(z) =
'             s * Log(T)
'           + (z + s - 1/2) * Log1p(s / T)
'           - s
'           + Log1p( (A(z+s) - A(z)) / A(z) )
'
'   The 0.5*Log(2*Pi) term cancels in the difference and is absent here. The
'   series difference is formed directly, not by subtracting two series:
'
'       A(z+s) - A(z) = -s * SUM_k Pk / [ (z-1+k)(z+s-1+k) ]
'
'   so no cancellation occurs anywhere in the computation.
'
' ACCURACY
'   Held to LogGammaDelta.all.output in benchmark/accuracy_contracts.csv.
'   Measured worst relative error 6.9E-15 inside the documented regime
'   (Small / LargeArg <= 0.1) across Small in [0.25, ~10] and LargeArg up to
'   1E+50, validated against 50-digit
'   arithmetic. (VBA measurement is the authority; see benchmark/delta_seam_study.)
'
' DEPENDENCIES
'   - PROB_Log1p
'==============================================================================
'
'------------------------------------------------------------------------------
' The Lanczos series uses the shared module-level PROB_LANCZOS_* coefficients.
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Az                  As Double          'Lanczos series A(LargeArg)
    Dim dA                  As Double          'A(LargeArg + Increment) - A(LargeArg)
    Dim T                   As Double          'Shifted argument LargeArg + g - 1/2
    Dim Zm1                 As Double          'LargeArg - 1

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    Zm1 = LargeArg - 1#

    'Lanczos series A(LargeArg)
        Az = PROB_LANCZOS_P0
        Az = Az + PROB_LANCZOS_P1 / (Zm1 + 1#)
        Az = Az + PROB_LANCZOS_P2 / (Zm1 + 2#)
        Az = Az + PROB_LANCZOS_P3 / (Zm1 + 3#)
        Az = Az + PROB_LANCZOS_P4 / (Zm1 + 4#)
        Az = Az + PROB_LANCZOS_P5 / (Zm1 + 5#)
        Az = Az + PROB_LANCZOS_P6 / (Zm1 + 6#)
        Az = Az + PROB_LANCZOS_P7 / (Zm1 + 7#)
        Az = Az + PROB_LANCZOS_P8 / (Zm1 + 8#)

    'Direct series difference A(LargeArg + Increment) - A(LargeArg), no cancellation
        dA = PROB_LANCZOS_P1 / ((Zm1 + 1#) * (Zm1 + 1# + Increment))
        dA = dA + PROB_LANCZOS_P2 / ((Zm1 + 2#) * (Zm1 + 2# + Increment))
        dA = dA + PROB_LANCZOS_P3 / ((Zm1 + 3#) * (Zm1 + 3# + Increment))
        dA = dA + PROB_LANCZOS_P4 / ((Zm1 + 4#) * (Zm1 + 4# + Increment))
        dA = dA + PROB_LANCZOS_P5 / ((Zm1 + 5#) * (Zm1 + 5# + Increment))
        dA = dA + PROB_LANCZOS_P6 / ((Zm1 + 6#) * (Zm1 + 6# + Increment))
        dA = dA + PROB_LANCZOS_P7 / ((Zm1 + 7#) * (Zm1 + 7# + Increment))
        dA = dA + PROB_LANCZOS_P8 / ((Zm1 + 8#) * (Zm1 + 8# + Increment))
        dA = -Increment * dA

    'Shifted argument
        T = LargeArg + PROB_LANCZOS_G - 0.5

    'Stable difference (0.5*Log(2*Pi) cancels and is absent)
        PROB_LogGammaDelta = _
            Increment * Log(T) + _
            (LargeArg + Increment - 0.5) * PROB_Log1p(Increment / T) - _
            Increment + _
            PROB_Log1p(dA / Az)
End Function

Public Function PROB_LogBeta( _
    ByVal A As Double, _
    ByVal B As Double) _
    As Double
'
'==============================================================================
' PROB_LogBeta
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(Beta(A, B)) = LogGamma(A) + LogGamma(B) - LogGamma(A + B).
'
' PRECONDITION
'   A > 0 and B > 0.
'
' NUMERICAL POLICY (two regimes)
'   - Half-integer cases use PROB_LogGammaHalfDiff.
'   - Unbalanced arguments (Small / Large < PROB_LOGBETA_STABLE_RATIO) use the
'     stable log-gamma difference:
'
'         Log(Beta) = LogGamma(Small) - PROB_LogGammaDelta(Large, Small)
'
'     PROB_LogGammaDelta forms LogGamma(Large + Small) - LogGamma(Large) as a
'     single expression, so the two large log-gamma values are never subtracted.
'     This is accurate across the whole unbalanced range, including extreme
'     ratios, and replaces the earlier one-term asymptotic branch.
'   - Balanced arguments use the defining identity
'     LogGamma(A) + LogGamma(B) - LogGamma(A + B).
'
' CROSSOVER
'   PROB_LOGBETA_STABLE_RATIO (0.1) is the switch between the two regimes. The
'   constant is validated by the committed VBA seam study (maximum error on each
'   side, continuity across the switch, non-integer Small, multiple absolute
'   scales, and symmetry after argument ordering) and by an independent holdout
'   that straddles the seam (ratios 0.099, 0.101, 0.11). The corresponding
'   PROB_LogBeta accuracy contracts are validated and frozen.
'
' DEPENDENCIES
'   - PROB_LogGamma, PROB_LogGammaHalfDiff, PROB_LogGammaDelta
'   - PROB_HALF_LOG_PI, PROB_LOGBETA_STABLE_RATIO
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LargeArg           As Double
    Dim SmallArg           As Double

'------------------------------------------------------------------------------
' HALF-INTEGER SHORTCUTS
'------------------------------------------------------------------------------
    'Log(Beta(A, 1/2)) = 0.5*Log(Pi) - (LogGamma(A + 1/2) - LogGamma(A))
        If B = 0.5 And A >= 1# Then
            PROB_LogBeta = PROB_HALF_LOG_PI - PROB_LogGammaHalfDiff(A)
            Exit Function
        End If

    'Beta is symmetric in its arguments
        If A = 0.5 And B >= 1# Then
            PROB_LogBeta = PROB_HALF_LOG_PI - PROB_LogGammaHalfDiff(B)
            Exit Function
        End If

'------------------------------------------------------------------------------
' ORDER ARGUMENTS
'------------------------------------------------------------------------------
        If A >= B Then
            LargeArg = A
            SmallArg = B
        Else
            LargeArg = B
            SmallArg = A
        End If

'------------------------------------------------------------------------------
' UNBALANCED ARGUMENTS
'------------------------------------------------------------------------------
    'For unbalanced arguments the literal three-log-gamma identity cancels
    'catastrophically. Compute Log(Beta) from the stable log-gamma difference,
    'which never forms and subtracts the two large log-gamma values:
    '    Log(Beta) = LogGamma(Small) - [LogGamma(Large + Small) - LogGamma(Large)]
    '
    'The delta kernel is only defined and measured for LargeArg >= 1, so that
    'precondition is enforced here rather than assumed. Both shapes far below
    'one is NOT the cancelling case: none of the three log-gamma values is
    'large, so the literal identity is well conditioned, while the delta
    'arrangement leaves its validated Lanczos regime and loses accuracy
    '(measured: ~2E-6 absolute at LargeArg = 1E-12, ~9E-3 at 1E-16).
    'Nested rather than a single And: VBA does not short-circuit, so the ratio
    'must not be formed until LargeArg is known to be at least one.
        If LargeArg >= 1# Then
            If SmallArg / LargeArg < PROB_LOGBETA_STABLE_RATIO Then
                PROB_LogBeta = _
                    PROB_LogGamma(SmallArg) - _
                    PROB_LogGammaDelta(LargeArg, SmallArg)
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' GENERAL CASE
'------------------------------------------------------------------------------
        PROB_LogBeta = _
            PROB_LogGamma(A) + _
            PROB_LogGamma(B) - _
            PROB_LogGamma(A + B)
End Function

'==============================================================================
' POSITIVE-RATIO DISPATCH, STIRLING ERROR AND LOG-DENSITY KERNELS
'==============================================================================

Public Function PROB_ClassifyPositiveRatio( _
    ByVal MathematicallyPositive As Boolean, _
    ByVal StandardX As Double, _
    ByVal Cutoff As Double) _
    As PROB_PositiveRatioClass
'
'==============================================================================
' PROB_ClassifyPositiveRatio
'------------------------------------------------------------------------------
' PURPOSE
'   Decides which evaluation path a standardized argument requires, for
'   ICR-P1-01A (#13).
'
' WHY THE DECISION LIVES AT THE CALLER
'   PROB_TryGammaRoutedP and _Q, and the kernels behind them, receive only
'   the rounded StandardX. A
'   mathematically positive ratio that underflowed is indistinguishable there
'   from a genuine support value of zero, so their boundary handling is
'   CORRECT given what they are told and must not be made conditional. Only
'   the caller still holds the fact that the input was positive.
'
'   This function does not compute anything. It classifies, so that the
'   caller decides and the shared kernels still own the arithmetic.
'
' THE THREE STATES
'     MathematicallyPositive and StandardX = 0   -> PROB_PRC_HARD_UNDERFLOW
'     StandardX > 0 and StandardX < Cutoff       -> PROB_PRC_PRECISION_RECOVERY
'     otherwise                                  -> PROB_PRC_DIRECT
'
'   Hard underflow is tested FIRST and independently of Cutoff. It is not the
'   bottom of the precision scale: a stored zero retains no information about
'   the ratio, while a positive subnormal retains some. Writing this as
'   StandardX <= Cutoff would give the same answers today and silently erase
'   the distinction the moment a cutoff moved.
'
' WHY THE COMPARISON IS STRICT
'   Cutoff is a power of two derived from PROB_MIN_NORMAL, and the holdout
'   confirmed the boundary in retained significand bits. PROB_MIN_NORMAL / 16#
'   is 2 ^ -1026, so a strict < routes the largest 48-bit subnormal and leaves
'   the smallest 49-bit value on the direct path. A <= would move both
'   boundaries by one bucket, past the confirmed evidence.
'
' ARGUMENTS
'   MathematicallyPositive  True when the caller has established that the
'                           exact ratio is strictly positive. At every #13
'                           call site this holds because X > 0 is guaranteed
'                           before standardization and the scale is validated
'                           positive and finite.
'   StandardX               The stored standardized argument.
'   Cutoff                  PROB_PRS_CUTOFF_48BIT or PROB_PRS_CUTOFF_40BIT,
'                           per the surface being evaluated. The two families
'                           do not share a cumulative boundary.
'
' RETURNS
'   A PROB_PositiveRatioClass value. Never raises.
'
' UPDATED
'   2026-08-15
'==============================================================================
'
'------------------------------------------------------------------------------
' CLASSIFY
'------------------------------------------------------------------------------
    'Hard underflow first, and never via the cutoff: a stored zero is a
    'different kind of loss from a positive subnormal, not a smaller one
        If MathematicallyPositive And StandardX = 0# Then
            PROB_ClassifyPositiveRatio = PROB_PRC_HARD_UNDERFLOW
            Exit Function
        End If

    'Strict less-than: see WHY THE COMPARISON IS STRICT above
        If StandardX > 0# Then
            If StandardX < Cutoff Then
                PROB_ClassifyPositiveRatio = PROB_PRC_PRECISION_RECOVERY
                Exit Function
            End If
        End If

        PROB_ClassifyPositiveRatio = PROB_PRC_DIRECT
End Function

Public Function PROB_TryPositiveRatioTails( _
    ByVal Shape As Double, _
    ByVal LogStandardX As Double, _
    ByRef P As Double, _
    ByRef Q As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryPositiveRatioTails
'------------------------------------------------------------------------------
' PURPOSE
'   Lower and upper Gamma tails for a standardized argument that is
'   mathematically positive but stored as a low-significand subnormal or as
'   zero, for ICR-P1-01A (#13). The argument enters as its logarithm, which
'   the caller forms from the original operands, so nothing is lost to the
'   rounding of the ratio.
'
'       Log P = Shape * LogStandardX - LogGamma(1 + Shape)
'       P     = Exp(Log P)
'       Q     = -Expm1(Log P)
'
'   This is the leading term of the lower series. The next term is smaller
'   by the factor StandardX * Shape / (Shape + 1), below 2 ^ -1026 in the
'   region this function accepts, so it cannot change a binary64 result.
'
' PRECONDITION
'   The caller classified the argument with PROB_ClassifyPositiveRatio and
'   did not get PROB_PRC_DIRECT. LogStandardX is then below
'   PROB_PRS_LOG_RATIO_MAX; a larger value is refused, not evaluated.
'
' INPUTS
'   Shape         Gamma shape parameter (df / 2 for Chi-square), > 0
'   LogStandardX  Log(X) - Log(ScaleParam), or Log(X) - Log(2) for Chi-square
'
' RETURNS
'   Boolean
'     TRUE  => P and Q hold the lower and upper tail.
'     FALSE => The inputs are outside the recovery region, or the assembled
'              probability left [0, 1] (FailMsg set).
'
' NOTES
'   Above PROB_PRS_TAIL_SHAPE_MAX the lower tail is exactly zero in binary64
'   and is returned without arithmetic: the products would otherwise overflow
'   for the largest accepted shapes.
'
' DEPENDENCIES
'   - PROB_TryLogGamma1p
'   - PROB_TryExp
'   - PROB_Expm1
'
' UPDATED
'   2026-11-13
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogGamma1pShape     As Double          'LogGamma(1 + Shape)
    Dim LogP                As Double          'Logarithm of the lower tail
'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    P = 0#: Q = 0#
    If Not PROB_IsFinite(Shape) Or Not PROB_IsFinite(LogStandardX) Then
        FailMsg = "Positive-ratio recovery requires finite inputs"
        Exit Function
    End If
    If Shape <= 0# Or LogStandardX >= PROB_PRS_LOG_RATIO_MAX Then
        FailMsg = "Positive-ratio recovery was called outside its region"
        Exit Function
    End If
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'The lower tail is exactly zero for these shapes; see NOTES
        If Shape > PROB_PRS_TAIL_SHAPE_MAX Then
            Q = 1#
            PROB_TryPositiveRatioTails = True
            Exit Function
        End If

        If Not PROB_TryLogGamma1p(Shape, LogGamma1pShape, FailMsg) Then
            Exit Function
        End If

        LogP = Shape * LogStandardX - LogGamma1pShape

    'A positive logarithm would be a probability above one
        If LogP > 0# Then
            FailMsg = "Positive-ratio recovery produced an invalid probability"
            Exit Function
        End If

        If Not PROB_TryExp(LogP, P) Then
            FailMsg = "Positive-ratio recovery produced an invalid probability"
            Exit Function
        End If

    'Q = -Expm1(Log P): never 1 - Exp(Log P), which cancels when P is tiny
        If P = 0# Then
            Q = 1#
        Else
            Q = -PROB_Expm1(LogP)
        End If

        PROB_TryPositiveRatioTails = True
End Function

Public Function PROB_TryPositiveRatioLogPdf( _
    ByVal Shape As Double, _
    ByVal LogStandardX As Double, _
    ByVal StandardX As Double, _
    ByVal LogScale As Double, _
    ByRef LogPdf As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryPositiveRatioLogPdf
'------------------------------------------------------------------------------
' PURPOSE
'   Gamma log-density for a standardized argument that is mathematically
'   positive but stored as a low-significand subnormal or as zero, for
'   ICR-P1-01A (#13).
'
'       log f = (Shape - 1) * LogStandardX - StandardX
'               - LogGamma(Shape) - LogScale
'
'   The literal form is the accurate one here. Its cancellation appears at
'   large Shape near the mode, far from this region, and the Loader form of
'   PROB_TryGammaLogPdf needs the stored StandardX, which is what was lost.
'
' PRECONDITION
'   As for PROB_TryPositiveRatioTails. The caller has enforced
'   Shape <= PROB_DENSITY_SHAPE_MAX.
'
' INPUTS
'   Shape         Gamma shape parameter (df / 2 for Chi-square), > 0
'   LogStandardX  Log(X) - Log(ScaleParam), or Log(X) - Log(2) for Chi-square
'   StandardX     The stored standardized argument, possibly zero
'   LogScale      Log(ScaleParam), or Log(2) for Chi-square
'
' RETURNS
'   Boolean
'     TRUE  => LogPdf holds the natural-log density.
'     FALSE => The inputs are outside the recovery region (FailMsg set).
'
' DEPENDENCIES
'   - PROB_LogGamma
'
' UPDATED
'   2026-11-13
'==============================================================================
'
'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    If Not PROB_IsFinite(Shape) Or Not PROB_IsFinite(LogStandardX) Then
        FailMsg = "Positive-ratio recovery requires finite inputs"
        Exit Function
    End If
    If Shape <= 0# Or Shape > PROB_DENSITY_SHAPE_MAX _
        Or LogStandardX >= PROB_PRS_LOG_RATIO_MAX Then
        FailMsg = "Positive-ratio recovery was called outside its region"
        Exit Function
    End If
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    LogPdf = (Shape - 1#) * LogStandardX _
             - StandardX _
             - PROB_LogGamma(Shape) _
             - LogScale

    PROB_TryPositiveRatioLogPdf = True
End Function

Public Function PROB_StirlingError( _
    ByVal n As Double) _
    As Double
'
'==============================================================================
' PROB_StirlingError
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Loader's Stirling error delta(N), defined by
'       Log(N!) = (N + 0.5) * Log(N) - N + 0.5 * Log(2 * Pi) + delta(N)
'   equivalently  N! = Sqr(2 * Pi * N) * (N / e) ^ N * Exp(delta(N)).
'
' WHY THIS EXISTS
'   delta(N) is O(1 / (12 * N)) and is therefore computed with full relative
'   accuracy at every N. Any quantity that would otherwise be assembled by
'   subtracting two large log-gammas can instead be assembled from three small
'   deltas plus an exactly-computed leading term. Consumers: PROB_LogChoose,
'   PROB_TryGammaLogPdf, PROB_TryBetaLogPdf, and the binomial and Poisson mass
'   functions in M_STATS_PROBDIST_DISCRETE.
'
' PRECONDITION
'   N >= 0.
'
' METHOD / PROVENANCE
'   Catherine Loader, "Fast and Accurate Computation of Binomial Probabilities"
'   (2000), the arrangement used by R's dbinom and dpois. Public.
'
'   - N on the half-integer grid at or below 15: an exact stored value. The
'     log-gamma route is accurate only to about 1E-12 RELATIVE there, and delta
'     is small, so a stored constant is both faster and better.
'   - N off the grid and at or below 15: upward recurrence to the asymptotic
'     region. This avoids importing the absolute error of PROB_LogGamma into
'     Gamma-series prefactors whose public contract is tighter.
'   - N above 15: the asymptotic series in 1 / N, truncated by magnitude.
'   - N below 0.5: the same upward recurrence, with the first step evaluated as
'     Log1p(N) - Log(N) so that the ratio is never formed. Subsequent steps use
'     PROB_Log1p(1 / N), where the reciprocal is bounded by two.
'
' ACCURACY
'   The authoritative measured accuracy contract lives in
'   benchmark/accuracy_contracts.csv (StirlingError.all.output: 1E-13 absolute;
'   independent holdout worst 3.57E-14 - the earlier 3E-17 was overfit to its
'   grid). RELATIVE error is the wrong metric here: it reaches 1.5E-13 near
'   N = 501, where delta is 1.67E-04, so what propagates into a log-probability
'   is the absolute error.
'
'   The small-N table constants are written as a two-part sum, hi + lo, where hi
'   is the value to 15 significant digits and lo is the residual. VBA source
'   literals hold only about 15 significant digits, so the residual term
'   restores the missing low-order bits at load time. Each part is itself a
'   <= 15-digit literal that the editor preserves.
'
' DOMAIN
'   Finite for every N from the smallest positive Double upward. The earlier
'   arrangement formed (N + 1) / N and raised an overflow below N = 2 ^ -1024,
'   which reached the public surface as a refused density for a shape whose
'   true density was small and representable.
'
' DEPENDENCIES
'   - PROB_Log1p            (M_STATS_PROBDIST_CORE)
'   - PROB_HALF_LOG_TWO_PI  (M_STATS_PROBDIST_CORE)
'
' UPDATED
'   2026-08-28 - #23: off-grid values recur to the asymptotic anchor instead of
'                importing the LogGamma error floor into Gamma-series P.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE CONSTANTS
'------------------------------------------------------------------------------
    'Coefficients of the asymptotic series delta(N) ~ S0/N - S1/N^3 + S2/N^5 ...
        Const S0 As Double = 8.33333333333333E-02     '1 / 12
        Const S1 As Double = 2.77777777777778E-03     '1 / 360
        Const S2 As Double = 7.93650793650794E-04     '1 / 1260
        Const S3 As Double = 5.95238095238095E-04     '1 / 1680
        Const S4 As Double = 8.41750841750842E-04     '1 / 1188

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TwoN                As Double          'N doubled, to test the half-integer grid
    Dim NSquared            As Double          'N * N, the series variable

'------------------------------------------------------------------------------
' SMALL ARGUMENT
'------------------------------------------------------------------------------
    'Below the smallest tabulated positive point the correction is not used
        If n < 0.5 Then
            'Below the tabulated domain recurse up one unit, from
            'Log Gamma(n) = Log Gamma(n + 1) - Log(n):
            '  delta(n) = delta(n + 1) + (n + 0.5) * Log((n + 1) / n) - 1
            'delta(0) is 0 by convention. An off-grid n + 1 continues upward
            'until it reaches the asymptotic anchor; a half-integer lands on the
            'stored table. This is bounded by sixteen calls.
            'The log of the ratio is taken as Log1p(n) - Log(n) and the ratio
            'itself is never formed. Forming it overflows once 1 / n leaves
            'the Double range, at n = 2 ^ -1024, which is inside the accepted
            'shape domain: the guard has no lower cutoff. Measured in
            'benchmark/stirling_overflow_probe. PROB_Log1p returns n
            'unchanged once 1 + n rounds to one, so nothing here needs the
            'increment to survive either.
            If n <= 0# Then
                PROB_StirlingError = 0#
            Else
                PROB_StirlingError = _
                    PROB_StirlingError(n + 1#) + _
                    (n + 0.5) * (PROB_Log1p(n) - Log(n)) - 1#
            End If
            Exit Function
        End If

'------------------------------------------------------------------------------
' TABULATED REGION
'------------------------------------------------------------------------------
    'Use exact stored values on the half-integer grid up to 15
        If n <= 15# Then
            TwoN = 2# * n

            If TwoN = Int(TwoN) Then
                Select Case CLng(TwoN)
            Case 0: PROB_StirlingError = 0#                        'delta(0)
            Case 1: PROB_StirlingError = 0.153426409720027 + 3.45291383939271E-16   'delta(0.5)
            Case 2: PROB_StirlingError = 8.10614667953273E-02 - 4.17803297364056E-17 'delta(1)
            Case 3: PROB_StirlingError = 5.48141210519177E-02 - 4.61038612976516E-17 'delta(1.5)
            Case 4: PROB_StirlingError = 4.13406959554093E-02 - 5.90617791859288E-18 'delta(2)
            Case 5: PROB_StirlingError = 3.31628735199363E-02 - 1.25148894902589E-17 'delta(2.5)
            Case 6: PROB_StirlingError = 2.76779256849983E-02 + 3.91487892927462E-17 'delta(3)
            Case 7: PROB_StirlingError = 2.37461636562975E-02 - 4.02866972090991E-18 'delta(3.5)
            Case 8: PROB_StirlingError = 2.07906721037651E-02 - 6.88847722823215E-18 'delta(4)
            Case 9: PROB_StirlingError = 1.84884505326732E-02 - 1.47692206425174E-17 'delta(4.5)
            Case 10: PROB_StirlingError = 1.66446911898212E-02 - 7.83680513462641E-18 'delta(5)
            Case 11: PROB_StirlingError = 1.51349732219174E-02 - 2.11264861631178E-17 'delta(5.5)
            Case 12: PROB_StirlingError = 1.38761288230707E-02 + 4.79987457270238E-17 'delta(6)
            Case 13: PROB_StirlingError = 1.28104652429202E-02 + 2.69242506552811E-17 'delta(6.5)
            Case 14: PROB_StirlingError = 1.18967099458918E-02 - 2.99049442758823E-17 'delta(7)
            Case 15: PROB_StirlingError = 1.11045597582069E-02 + 1.73266307551973E-17 'delta(7.5)
            Case 16: PROB_StirlingError = 1.04112652619721E-02 - 3.50252143286747E-18 'delta(8)
            Case 17: PROB_StirlingError = 9.7994161261588E-03 + 3.29839037340201E-18   'delta(8.5)
            Case 18: PROB_StirlingError = 9.25546218271273E-03 + 2.9177286366331E-18   'delta(9)
            Case 19: PROB_StirlingError = 8.76870013413939E-03 - 4.53704495273054E-18  'delta(9.5)
            Case 20: PROB_StirlingError = 8.33056343336287E-03 + 1.25646931865963E-18  'delta(10)
            Case 21: PROB_StirlingError = 7.93411456431402E-03 + 5.47249562490943E-19  'delta(10.5)
            Case 22: PROB_StirlingError = 7.57367548795184E-03 + 7.94972024211595E-19  'delta(11)
            Case 23: PROB_StirlingError = 7.24455430132038E-03 + 3.17954619660155E-18  'delta(11.5)
            Case 24: PROB_StirlingError = 6.94284010720953E-03 - 1.34335847336525E-19  'delta(12)
            Case 25: PROB_StirlingError = 6.66524703270768E-03 + 2.4423561808954E-18   'delta(12.5)
            Case 26: PROB_StirlingError = 6.40899418800421E-03 - 2.93156036891702E-18  'delta(13)
            Case 27: PROB_StirlingError = 6.17171226303946E-03 - 2.35246539520223E-18  'delta(13.5)
            Case 28: PROB_StirlingError = 5.95137011275885E-03 - 2.26437558395353E-18  'delta(14)
            Case 29: PROB_StirlingError = 5.74621651301012E-03 - 4.31797389752291E-18  'delta(14.5)
            Case 30: PROB_StirlingError = 5.5547335519628E-03 + 1.37103868995979E-18   'delta(15)
    'Unreachable while 0.5 <= N <= 15 and TwoN is integral. Present so that a
    'broken invariant continues through the accurate off-grid path rather than
    'returning a silent zero.
                    Case Else
                        PROB_StirlingError = _
                            PROB_StirlingError(n + 1#) + _
                            (n + 0.5) * PROB_Log1p(1# / n) - 1#
                End Select

                Exit Function
            End If

    'Off the grid: recur upward to the asymptotic anchor. The previous defining
    'identity called PROB_LogGamma and contributed about 1E-14 absolute error
    'to the Stirling correction. That is inside StirlingError's own 1E-13
    'contract but becomes the same relative error in an incomplete-gamma
    'prefactor, breaching the tighter Gamma/Chi-square CDF contract (#23).
    'Here n >= 0.5, so 1 / n is bounded by two and cannot overflow.
            PROB_StirlingError = _
                PROB_StirlingError(n + 1#) + _
                (n + 0.5) * PROB_Log1p(1# / n) - 1#
            Exit Function
        End If

'------------------------------------------------------------------------------
' ASYMPTOTIC SERIES
'------------------------------------------------------------------------------
    'Truncate by magnitude; each cut sits below the Double round-off
        NSquared = n * n

        If n > 500# Then
            PROB_StirlingError = (S0 - S1 / NSquared) / n
        ElseIf n > 80# Then
            PROB_StirlingError = (S0 - (S1 - S2 / NSquared) / NSquared) / n
        ElseIf n > 35# Then
            PROB_StirlingError = (S0 - (S1 - (S2 - S3 / NSquared) / NSquared) / NSquared) / n
        Else
            PROB_StirlingError = (S0 - (S1 - (S2 - (S3 - S4 / NSquared) / NSquared) / NSquared) / NSquared) / n
        End If
End Function

Public Function PROB_TryDeviancePart( _
    ByVal X As Double, _
    ByVal MeanPart As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                          LOADER DEVIANCE COMPONENT
'------------------------------------------------------------------------------
' PURPOSE
'   Computes Loader's deviance component
'
'       bd0(X, MeanPart) = X * Log(X / MeanPart) + MeanPart - X
'
'   without cancellation when X is close to MeanPart
'
' WHY THIS EXISTS
'   The saddle-point form of a density or of an incomplete-beta prefactor is
'   exp(-bd0) times a slowly varying factor. Near the mean the three terms of
'   bd0 cancel, and the literal expression loses every digit; the series does
'   not
'
' INPUTS
'   X
'     Observed part; X >= 0
'
'   MeanPart
'     Expected part; MeanPart > 0
'
'   Result
'     Receives the non-negative deviance component
'
'   FailMsg
'     Receives the failure description when the function returns FALSE
'
' RETURNS
'   Boolean
'     TRUE  => Result contains the non-negative deviance component
'     FALSE => The bounded series did not converge, or the direct expression
'              was negative by more than rounding
'
' BEHAVIOR
'   - X <= 0 returns the limit MeanPart
'   - Abs(X - MeanPart) < 0.1 * (X + MeanPart): Loader's convergent odd-power
'     series
'   - Otherwise the direct expression, with one logarithm of a ratio (#175):
'       X * Log1p((X - MeanPart) / MeanPart) - (X - MeanPart) while X is
'       within a factor of two of MeanPart, where X - MeanPart is exact;
'       X * Log(X / MeanPart) - (X - MeanPart) beyond it
'   - With an argument outside PROB_BD0_RATIO_MIN to PROB_BD0_RATIO_MAX the
'     ratio could overflow, and the two logarithms are subtracted instead
'
' ERROR POLICY
'   Predictable numerical failure is reported through FALSE and FailMsg.
'   Nothing is raised
'
' DEPENDENCIES
'   - PROB_Log1p
'   - PROB_BD0_MAX_ITER, PROB_BD0_RATIO_MIN, PROB_BD0_RATIO_MAX, PROB_MACH_EPS
'
' NOTES
'   Subtracting Log(X) - Log(MeanPart) rounds each logarithm at its own size,
'   and the difference loses a factor of about Log(X) / Log(X / MeanPart):
'   3.7E-13 in an incomplete-beta prefactor at shapes of a few hundred, and
'   4.9E-12 in a Gamma density, both measured in Excel before #175
'
'   This is a low-level primitive with a fragile contract. The Beta case needs
'   the DECOMPOSITION bd0(A, N*X) + bd0(B, N*Y) rather than a raw deviance, and
'   passing the wrong arrangement produces a plausible wrong number rather than
'   an error. PROB_TryGammaLogPdf and PROB_TryBetaLogPdf encapsulate the correct
'   arrangements and should be used in preference to calling this directly
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Difference          As Double          'X - MeanPart
    Dim SumArguments        As Double          'X + MeanPart
    Dim V                   As Double          'Scaled difference
    Dim V2                  As Double          'V squared
    Dim Ej                  As Double          'Series numerator
    Dim Term                As Double          'Current series term
    Dim SumValue            As Double          'Current series sum
    Dim NewSum              As Double          'Updated series sum
    Dim ScaleValue          As Double          'Convergence scale
    Dim IterIdx             As Long            'Iteration index

'------------------------------------------------------------------------------
' HANDLE X = 0
'------------------------------------------------------------------------------
    'The limiting deviance component is MeanPart
        If X <= 0# Then
            Result = MeanPart
            PROB_TryDeviancePart = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' USE THE SERIES NEAR EQUALITY
'------------------------------------------------------------------------------
    'Form the difference and the sum that choose the branch
        Difference = X - MeanPart
        SumArguments = X + MeanPart
    'Sum the convergent series until a term no longer changes the sum
        If Abs(Difference) < 0.1 * SumArguments Then
            V = Difference / SumArguments
            V2 = V * V
            SumValue = Difference * V
            Ej = 2# * X * V
            For IterIdx = 1 To PROB_BD0_MAX_ITER
                Ej = Ej * V2
                Term = Ej / (2# * CDbl(IterIdx) + 1#)
                NewSum = SumValue + Term
                If NewSum = SumValue Then
                    Result = NewSum
                    PROB_TryDeviancePart = True
                    Exit Function
                End If
                ScaleValue = Abs(NewSum)
                If ScaleValue < 1# Then ScaleValue = 1#
                If Abs(Term) <= PROB_MACH_EPS * ScaleValue Then
                    Result = NewSum
                    PROB_TryDeviancePart = True
                    Exit Function
                End If
                SumValue = NewSum
            Next IterIdx
            FailMsg = "Loader deviance series failed to converge in " & _
                      PROB_BD0_MAX_ITER & " iterations"
            Exit Function
        End If

'------------------------------------------------------------------------------
' USE THE DIRECT EXPRESSION AWAY FROM EQUALITY
'------------------------------------------------------------------------------
    'Away from equality the direct expression is well conditioned once it
    'takes one logarithm of a ratio: Log1p of the exact difference within a
    'factor of two, the ratio itself beyond it, and the two logarithms only
    'where a ratio of the arguments could overflow
        If X < PROB_BD0_RATIO_MIN Or X > PROB_BD0_RATIO_MAX _
            Or MeanPart < PROB_BD0_RATIO_MIN Or MeanPart > PROB_BD0_RATIO_MAX Then
            Result = X * (Log(X) - Log(MeanPart)) + MeanPart - X
        ElseIf X >= 0.5 * MeanPart And X <= 2# * MeanPart Then
            Result = X * PROB_Log1p(Difference / MeanPart) - Difference
        Else
            Result = X * Log(X / MeanPart) - Difference
        End If
    'Clamp a tiny negative round-off to the mathematical lower bound zero
        If Result < 0# Then
            If Abs(Result) <= PROB_MACH_EPS * (X + MeanPart) Then
                Result = 0#
            Else
                FailMsg = "Loader deviance calculation produced a negative value"
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report a valid deviance component
        PROB_TryDeviancePart = True

End Function

Public Function PROB_TryGammaLogPdf( _
    ByVal StandardX As Double, _
    ByVal Shape As Double, _
    ByVal LogRatio As Double, _
    ByVal LogScale As Double, _
    ByRef LogPdf As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaLogPdf
'------------------------------------------------------------------------------
' PURPOSE
'   Stable Gamma log-density via Loader''s deviance and StirlingError, free of
'   the (Shape-1)*Log(y) - y - LogGamma(Shape) cancellation that loses accuracy
'   at large Shape near the mode.
'
'       log f = -bd0(Shape, StandardX) + 0.5*Log(Shape) - LogRatio
'               - 0.5*Log(2*Pi) - StirlingError(Shape) - LogScale
'
' PRECONDITION
'   StandardX > 0, Shape > 0. Caller handles X = 0, validation and the X/Scale
'   overflow (density zero); this routine computes the interior log-density.
'
' INPUTS
'   StandardX   X / ScaleParam (the standardized variate y)
'   Shape       Gamma shape parameter
'   LogRatio    Log(X) - Log(ScaleParam), i.e. Log(StandardX), formed by the
'               caller without dividing extreme operands
'   LogScale    Log(ScaleParam)
'
' RETURNS
'   Boolean
'     TRUE  => LogPdf holds the natural-log density.
'     FALSE => The deviance series did not converge (FailMsg set).
'
' DEPENDENCIES
'   - PROB_TryDeviancePart
'   - PROB_StirlingError
'   - PROB_HALF_LOG_TWO_PI
'
' UPDATED
'   2026-07-25
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Deviance            As Double          'Loader deviance bd0(Shape, y)
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    If Not PROB_TryDeviancePart(Shape, StandardX, Deviance, FailMsg) Then
        PROB_TryGammaLogPdf = False
        Exit Function
    End If

    LogPdf = -Deviance _
             + 0.5 * Log(Shape) _
             - LogRatio _
             - PROB_HALF_LOG_TWO_PI _
             - PROB_StirlingError(Shape) _
             - LogScale
'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    PROB_TryGammaLogPdf = True
End Function

Public Function PROB_TryBetaLogPdf( _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal Alpha As Double, _
    ByVal BetaShape As Double, _
    ByVal LogX As Double, _
    ByVal LogY As Double, _
    ByRef LogPdf As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryBetaLogPdf
'------------------------------------------------------------------------------
' PURPOSE
'   Stable Beta log-density via Loader''s deviance and StirlingError, free of the
'   (a-1)*Log(x) + (b-1)*Log(1-x) - LogBeta(a,b) cancellation at large shapes.
'   The deviance is the Loader DECOMPOSITION
'
'       D = bd0(Alpha, N*X) + bd0(BetaShape, N*Y),   N = Alpha + BetaShape
'
'   evaluated by PROB_TryDeviancePart; forming the raw a*Log(a/(N*x)) +
'   b*Log(b/(N*y)) instead would reintroduce the cancellation.
'
'       log f = -D + 0.5*(Log(Alpha) + Log(BetaShape) - Log(N))
'               - LogX - LogY - 0.5*Log(2*Pi)
'               - StirlingError(Alpha) - StirlingError(BetaShape)
'               + StirlingError(N)
'
' WHY THE COMPLEMENT IS AN ARGUMENT
'   Y is supplied by the caller and NEVER reconstructed as 1 - X here. When X
'   rounds to 1 its true complement can be far below half an ulp of 1, yet the
'   caller may hold it exactly (the F wrapper''s logistic pair). Recomputing
'   1 - X at that point destroys the complement and, through the deviance,
'   the entire density (CR-P1-01B). When a product N*X or N*Y falls below
'   PROB_BLP_TINY_PRODUCT the matching deviance is formed directly in log
'   space from the caller''s stable LogX / LogY, so an underflowed product
'   cannot corrupt the result either.
'
' PRECONDITION
'   X >= 0, Y >= 0, X + Y = 1 up to rounding, Alpha > 0, BetaShape > 0. The
'   caller validates and handles exact endpoint densities.
'
' INPUTS
'   X           Evaluation point (or the F wrapper''s Beta variate U)
'   Y           Its complement, formed stably by the caller
'   Alpha       First Beta shape
'   BetaShape   Second Beta shape (named to avoid the Beta_Density argument)
'   LogX        Log(X), formed stably by the caller
'   LogY        Log(Y), formed stably by the caller (e.g. PROB_Log1p(-X))
'
' RETURNS
'   Boolean
'     TRUE  => LogPdf holds the natural-log density.
'     FALSE => A deviance series did not converge (FailMsg set).
'
' DEPENDENCIES
'   - PROB_TryDeviancePart
'   - PROB_StirlingError
'   - PROB_HALF_LOG_TWO_PI
'
' UPDATED
'   2026-07-25 - CR-P1-01B: complement passed explicitly, log-form fallback
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim n                   As Double          'Alpha + BetaShape
    Dim MX                  As Double          'N * X, first deviance argument
    Dim MY                  As Double          'N * Y, second deviance argument
    Dim DevAlpha            As Double          'bd0(Alpha, N*X)
    Dim DevBeta             As Double          'bd0(BetaShape, N*Y)
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    n = Alpha + BetaShape
    MX = n * X
    MY = n * Y

    'First deviance: log-form when the product underflows, series otherwise.
    'bd0(a, m) = a * (Log(a) - Log(m)) + m - a with Log(m) = Log(N) + LogX.
    If MX < PROB_BLP_TINY_PRODUCT Then
        DevAlpha = Alpha * (Log(Alpha) - (Log(n) + LogX)) + MX - Alpha
    ElseIf Not PROB_TryDeviancePart(Alpha, MX, DevAlpha, FailMsg) Then
        PROB_TryBetaLogPdf = False
        Exit Function
    End If

    'Second deviance, symmetrically.
    If MY < PROB_BLP_TINY_PRODUCT Then
        DevBeta = BetaShape * (Log(BetaShape) - (Log(n) + LogY)) + MY - BetaShape
    ElseIf Not PROB_TryDeviancePart(BetaShape, MY, DevBeta, FailMsg) Then
        PROB_TryBetaLogPdf = False
        Exit Function
    End If

    LogPdf = -(DevAlpha + DevBeta) _
             + 0.5 * (Log(Alpha) + Log(BetaShape) - Log(n)) _
             - LogX _
             - LogY _
             - PROB_HALF_LOG_TWO_PI _
             - PROB_StirlingError(Alpha) _
             - PROB_StirlingError(BetaShape) _
             + PROB_StirlingError(n)
'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    PROB_TryBetaLogPdf = True
End Function

Public Function PROB_LogChoose( _
    ByVal n As Double, _
    ByVal K As Double) _
    As Double
'
'==============================================================================
' PROB_LogChoose
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(C(N, K)), the natural logarithm of the binomial coefficient.
'
' WHY THIS EXISTS
'   C(N, K) overflows a Double at N = 1030 while Log(C(N, K)) stays finite to
'   N = 1E+308. A discrete mass function such as the hypergeometric needs the
'   logarithm rather than the coefficient. No production routine calls it at
'   present.
'
' PRECONDITION
'   0 <= K <= N. Callers validate; this kernel does not.
'
' METHOD / PROVENANCE
'   The Stirling decomposition
'       Log C(N,K) = 0.5 * Log(N / (2*Pi*K*(N-K)))
'                  + K * Log1p((N-K)/K) + (N-K) * Log1p(K/(N-K))
'                  + delta(N) - delta(K) - delta(N-K)
'   where delta is PROB_StirlingError. Every term is computed directly; nothing
'   large is subtracted from anything large.
'
' WHY NOT THE OBVIOUS ROUTES
'   -Log(N+1) - PROB_LogBeta(N-K+1, K+1) is exact algebra and numerically poor:
'   LogBeta subtracts two log-gammas of size N*Log(N), so its absolute error is
'   about 1.4E-09 at N = 1E+6, and the answer at K = 3 is only 39.65. Measured
'   relative error 3.4E-12 there, and 2.0E+00 at N = 2^53, K = 1, where N + 1
'   rounds back to N. Three PROB_LogGamma calls fail the same way. The product
'   form Prod (N-M+i)/i is accurate but costs Min(K, N-K) logarithms.
'
' ACCURACY
'   Relative error at or below 3.2E-16 across N in [2, 2^53] and all K.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim j                   As Double          'N - K, the complementary count
    Dim LeadingTerm         As Double          'The Sqr(N / (2*Pi*K*J)) factor, logged
    Dim EntropyTerm         As Double          'N * H(K/N), the dominant term

'------------------------------------------------------------------------------
' BOUNDARY CASES
'------------------------------------------------------------------------------
    'C(N,0) = C(N,N) = 1, so the logarithm is exactly zero
        If K <= 0# Or K >= n Then
            PROB_LogChoose = 0#
            Exit Function
        End If

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Complementary count
        j = n - K

    'Leading term, expanded so that K * J never overflows
        LeadingTerm = 0.5 * (Log(n) - Log(PROB_TWO_PI) - Log(K) - Log(j))

    'Entropy term. Both logarithms are of a ratio at least one, so neither
    'cancels; Log1p carries the case where that ratio is close to one
        EntropyTerm = K * PROB_Log1p(j / K) + j * PROB_Log1p(K / j)

    'Assemble with the three small Stirling corrections
        PROB_LogChoose = LeadingTerm + EntropyTerm + _
                         PROB_StirlingError(n) - PROB_StirlingError(K) - PROB_StirlingError(j)
End Function

'==============================================================================
' REGULARIZED INCOMPLETE BETA
'==============================================================================

Private Function PROB_IBetaUsesLoader( _
    ByVal A As Double, _
    ByVal B As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                CHOOSE THE FORM OF THE INCOMPLETE-BETA FACTOR
'------------------------------------------------------------------------------
' PURPOSE
'   Says whether the factor X^A * Y^B / Beta(A, B) takes the Loader
'   decomposition (TRUE) or the literal form (FALSE) at shapes A and B
'
' WHY THIS EXISTS
'   PROB_TryBetaRegularized and PROB_TryBetaTailsPair must form the same
'   factor, or the beta inverse solves a different function from the one the
'   forward call returns. One predicate keeps them together
'
' RETURNS
'   TRUE from A + B = PROB_IBETA_LOADER_MIN_SHAPE, where the literal form
'   degrades without bound (8.5E-13 at A = B = 1E4), and whenever both shapes
'   are at least PROB_IBETA_LOADER_MIN_EACH, where it lost up to 5.0E-13 in
'   Excel to the Loader form's few E-15 (#175). FALSE with a shape below
'   that and A + B below the first bound: the literal form the tiny-shape
'   contracts were validated against
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the Loader form at large shapes and wherever both are at least 1/2
        If A + B >= PROB_IBETA_LOADER_MIN_SHAPE Then
            PROB_IBetaUsesLoader = True
        ElseIf A >= PROB_IBETA_LOADER_MIN_EACH And B >= PROB_IBETA_LOADER_MIN_EACH Then
            PROB_IBetaUsesLoader = True
        Else
            PROB_IBetaUsesLoader = False
        End If

End Function

Public Function PROB_TryBetaRegularized( _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                         REGULARIZED INCOMPLETE BETA
'------------------------------------------------------------------------------
' PURPOSE
'   Computes the regularized incomplete beta function I_X(A, B)
'
' WHY THIS EXISTS
'   The Beta, F, Student t, Binomial and Negative binomial probabilities all
'   reduce to I_X(A, B). The caller passes both X and its complement Y, each
'   computed from a form that does not cancel, and this routine never forms
'   1 - X or 1 - Y internally. That one change is what makes the Student t CDF
'   exact near zero: with a single argument, X = df / (df + x^2) rounds to
'   exactly 1 as soon as x^2/df drops below 1.1E-16, and the CDF collapses to
'   exactly 0.5, losing eight digits
'
' INPUTS
'   X
'     Argument; X >= 0
'
'   Y
'     Complement of the argument; Y >= 0, and X + Y = 1 in exact arithmetic
'
'   A
'     First shape; A > 0
'
'   B
'     Second shape; B > 0
'
'   Result
'     Receives I_X(A, B); left unchanged on failure
'
'   FailMsg
'     Receives the failure description when the function returns FALSE
'
' RETURNS
'   Boolean
'     TRUE  => Result holds I_X(A, B)
'     FALSE => the continued fraction did not converge; FailMsg says so and
'              Result is left unchanged
'
' BEHAVIOR
'   - X <= 0 returns 0 and Y <= 0 returns 1, exactly
'   - The common factor X^A * Y^B / Beta(A, B) is formed in logs: the Loader
'     decomposition where PROB_IBetaUsesLoader says so, the literal form
'     elsewhere
'   - The continued fraction is evaluated at X below the mean and at Y, with
'     the shapes swapped, elsewhere
'   - The result is clamped to the closed unit interval
'   - From A + B = PROB_IBETA_PAIR_MIN_SHAPE, with both arguments inside the
'     unit interval, PROB_TryBetaRegularizedPair answers first: the smaller
'     argument is taken as given and the other is one minus it, formed
'     exactly as a pair of Doubles (#495). Where it declines, the steps above
'     answer as before
'   - Below it, PROB_TryBetaLambdaRoute answers from A + B =
'     PROB_IBETA_LAMBDA_MIN_SHAPE, and at any A + B where the absolute
'     logarithm of the factor reaches PROB_IBETA_PAIR_MIN_LOG, wherever
'     PROB_IBetaUsesLoader takes the Loader decomposition (#626). Where it
'     declines, the steps above answer as before
'
' ERROR POLICY
'   Predictable numerical failure is reported through FALSE and FailMsg.
'   Nothing is raised
'
' DEPENDENCIES
'   - PROB_IBetaUsesLoader
'   - PROB_LogBeta
'   - PROB_TryBetaLogPdf
'   - PROB_TryExp
'   - PROB_TryBetaContinuedFraction
'   - PROB_TryBetaRegularizedPair
'   - PROB_TryBetaLambdaRoute
'   - PROB_BP_Sum
'
' NOTES
'   One minus a Double of at least one half is a Double. So whichever of X
'   and Y the caller was given, the smaller is exact and the larger is one
'   minus it. The forms of the F, Student t and binomial callers round the
'   two apart; the relation then holds to that rounding
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogBt               As Double          'Log of the common beta factor
    Dim Bt                  As Double          'Common beta factor
    Dim CFValue             As Double          'Continued-fraction value
    Dim Value               As Double          'Working result
    Dim UsesLoader          As Boolean         'TRUE when the factor is the Loader decomposition
    Dim XH                  As Double          'X, high part
    Dim XL                  As Double          'X, low part
    Dim YH                  As Double          'Y, high part
    Dim YL                  As Double          'Y, low part

'------------------------------------------------------------------------------
' HANDLE BOUNDARIES
'------------------------------------------------------------------------------
    'Return boundary values exactly
        If X <= 0# Then
            Result = 0#
            PROB_TryBetaRegularized = True
            Exit Function
        End If
        If Y <= 0# Then
            Result = 1#
            PROB_TryBetaRegularized = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' TAKE THE PAIR ROUTE AT LARGE SHAPES
'------------------------------------------------------------------------------
    'From this size the continued fraction stagnates in one Double and the
    'factor feels the rounding of its arguments. Take the smaller argument as
    'given, form the other exactly, and carry both, the factor and the
    'fraction as pairs (#495)
        If A + B >= PROB_IBETA_PAIR_MIN_SHAPE And X < 1# And Y < 1# Then
            If X <= Y Then
                XH = X
                XL = 0#
                PROB_BP_Sum 1#, -X, YH, YL
            Else
                YH = Y
                YL = 0#
                PROB_BP_Sum 1#, -Y, XH, XL
            End If
            If PROB_TryBetaRegularizedPair(XH, XL, YH, YL, A, B, Value) Then
                Result = Value
                PROB_TryBetaRegularized = True
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' TAKE THE ROUTE IN LAMBDA AT MODERATE SHAPES
'------------------------------------------------------------------------------
    'Next to the mean the fraction below starts from a difference that cancels,
    'and in the tails its factor feels the rounding of the two means (#626)
        UsesLoader = PROB_IBetaUsesLoader(A, B)
        If UsesLoader And A + B >= PROB_IBETA_LAMBDA_MIN_SHAPE _
            And A + B < PROB_IBETA_PAIR_MIN_SHAPE Then
            If PROB_TryBetaLambdaRoute(X, Y, A, B, Value) Then
                Result = Value
                PROB_TryBetaRegularized = True
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' COMPUTE COMMON FACTOR
'------------------------------------------------------------------------------
    'Compute the log of X^A * Y^B / Beta(A, B); this factor is symmetric under
    'the simultaneous swap (X,A) <-> (Y,B), so one value serves both branches
    'The literal form subtracts quantities of size N*Log(N) and takes its
    'log-beta from a 15-digit Lanczos sum; the Loader decomposition removes
    'that subtraction (PROB_IBetaUsesLoader says where each is used). The
    'density carries A-1 and B-1 powers while this factor carries A and B,
    'hence the two added logs
        If UsesLoader Then
            If Not PROB_TryBetaLogPdf(X, Y, A, B, Log(X), Log(Y), LogBt, FailMsg) Then
                Exit Function
            End If
            LogBt = LogBt + Log(X) + Log(Y)
    'At small shapes only the far tail needs the route in lambda (#626)
            If A + B < PROB_IBETA_LAMBDA_MIN_SHAPE And LogBt <= -PROB_IBETA_PAIR_MIN_LOG Then
                If PROB_TryBetaLambdaRoute(X, Y, A, B, Value) Then
                    Result = Value
                    PROB_TryBetaRegularized = True
                    Exit Function
                End If
            End If
        Else
            LogBt = A * Log(X) + B * Log(Y) - PROB_LogBeta(A, B)
        End If
    'Exponentiate; underflow to zero is a valid result at the far edges
        If Not PROB_TryExp(LogBt, Bt) Then
            FailMsg = "Incomplete beta factor overflowed for A = " & A & _
                ", B = " & B
            Exit Function
        End If

'------------------------------------------------------------------------------
' EVALUATE CONTINUED FRACTION
'------------------------------------------------------------------------------
    'Use the direct expansion where it converges, the reflected one elsewhere;
    'note that the reflected branch consumes Y directly and never 1 - X
        If X < (A + 1#) / (A + B + 2#) Then
            If Not PROB_TryBetaContinuedFraction(A, B, X, CFValue, FailMsg) Then Exit Function
            Value = Bt * CFValue / A
        Else
            If Not PROB_TryBetaContinuedFraction(B, A, Y, CFValue, FailMsg) Then Exit Function
            Value = 1# - Bt * CFValue / B
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Clamp small numerical overshoots at the closed unit interval
        If Value < 0# Then Value = 0#
        If Value > 1# Then Value = 1#
    'Return the regularized value and report success
        Result = Value
        PROB_TryBetaRegularized = True

End Function

Private Function PROB_TryBetaLambdaRoute( _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                INCOMPLETE BETA FROM LAMBDA = A - (A + B) * X
'------------------------------------------------------------------------------
' PURPOSE
'   Computes I_X(A, B) from a common factor that carries its rounding errors
'   and the continued fraction of DiDonato and Morris
'
' WHY THIS EXISTS
'   The route in one Double of PROB_TryBetaRegularized passed the 1E-13
'   guarantee of the balanced Beta contracts next to the change of
'   orientation and in the tails, and adjacent values could run backwards
'   (#626). The two causes are separate, and this route corrects both
'
' INPUTS
'   X
'     Argument, inside (0, 1]
'
'   Y
'     Its complement, inside (0, 1]
'
'   A
'     First shape, positive
'
'   B
'     Second shape, positive
'
'   Result
'     Receives I_X(A, B), inside the closed unit interval
'
' RETURNS
'   TRUE with Result set. FALSE, with Result unchanged, when the factor
'   declines or the fraction does not converge; the caller then takes its
'   own route
'
' BEHAVIOR
'   - Forms the factor and Lambda in PROB_TryBetaCommonFactor
'   - Evaluates the fraction at X below (A + 1) / (A + B + 2), and at Y with
'     the shapes swapped and the sign of Lambda changed elsewhere
'   - Clamps the result to the closed unit interval
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   PROB_TryBetaCommonFactor, PROB_TryBetaLambdaFraction
'
' NOTES
'   The form of the fraction and both thresholds were chosen from Excel
'   measurements; benchmark/beta_fraction_study holds the derivation, the
'   alternatives and the times
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Factor              As Double          'X^A * Y^B / Beta(A, B)
    Dim Lambda              As Double          'A - (A + B) * X
    Dim Fraction            As Double          'Value of the continued fraction
    Dim Value               As Double          'Working result

'------------------------------------------------------------------------------
' FORM THE COMMON FACTOR
'------------------------------------------------------------------------------
    'Form the factor and the one difference the fraction needs
        If Not PROB_TryBetaCommonFactor(X, Y, A, B, Factor, Lambda) Then Exit Function

'------------------------------------------------------------------------------
' EVALUATE CONTINUED FRACTION
'------------------------------------------------------------------------------
    'Expand at X below the mean and at Y elsewhere
        If X < (A + 1#) / (A + B + 2#) Then
            If Not PROB_TryBetaLambdaFraction(A, B, X, Y, Lambda, Fraction) Then Exit Function
            Value = Factor * Fraction
        Else
            If Not PROB_TryBetaLambdaFraction(B, A, Y, X, -Lambda, Fraction) Then Exit Function
            Value = 1# - Factor * Fraction
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Clamp small numerical overshoots at the closed unit interval
        If Value < 0# Then Value = 0#
        If Value > 1# Then Value = 1#
        Result = Value
        PROB_TryBetaLambdaRoute = True

End Function

Private Function PROB_TryBetaCommonFactor( _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Factor As Double, _
    ByRef Lambda As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'             COMMON FACTOR OF THE INCOMPLETE BETA WITH ITS ERRORS
'------------------------------------------------------------------------------
' PURPOSE
'   Computes X^A * Y^B / Beta(A, B) and Lambda = A - (A + B) * X
'
' WHY THIS EXISTS
'   PROB_TryBetaLogPdf rounds N = A + B, N * X and N * Y to one Double each
'   before the deviances see them. The deviance at a mean M moves by
'   (1 - A / M) times a change of M, so the three rounding errors enter to
'   first order at the cost of a few products. What is left is the rounding
'   of the logarithm itself, which Exp multiplies by its size: only where
'   that size asks for it is the logarithm a pair of Doubles
'
' INPUTS
'   X
'     Argument, inside (0, 1]
'
'   Y
'     Its complement, inside (0, 1]
'
'   A
'     First shape, positive
'
'   B
'     Second shape, positive
'
'   Factor
'     Receives the common factor
'
'   Lambda
'     Receives A - (A + B) * X
'
' RETURNS
'   TRUE with both set. FALSE, with both not to be used, where a shape is
'   below PROB_BD0_RATIO_MIN, a mean is and its pair declines, or an
'   exponential overflows
'
' BEHAVIOR
'   - Takes the smaller of X and Y as given and the other as one minus it,
'     formed exactly
'   - Forms N, N * X and N * Y with their rounding errors
'   - Exponentiates the sum of the deviances and the small terms apart
'   - From an absolute logarithm of PROB_IBETA_PAIR_MIN_LOG, takes
'     PROB_TryBetaTailFactor instead; where that declines, the factor in one
'     Double stands
'   - With a mean below PROB_BD0_RATIO_MIN, takes PROB_TryBetaTailFactor at
'     once
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   PROB_BP_Sum, PROB_BP_Mul, PROB_BetaMeanDeviance, PROB_StirlingError,
'   PROB_TryExp, PROB_TryBetaTailFactor
'
' NOTES
'   A mean that small belongs to an argument below about 1E-97, where the
'   logarithm of the factor is large unless a shape is tiny
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim XH                  As Double          'X, high part
    Dim XL                  As Double          'X, low part
    Dim YH                  As Double          'Y, high part
    Dim YL                  As Double          'Y, low part
    Dim NH                  As Double          'A + B, high part
    Dim NL                  As Double          'A + B, low part
    Dim MXH                 As Double          'N * X, high part
    Dim MXL                 As Double          'N * X, low part
    Dim MYH                 As Double          'N * Y, high part
    Dim MYL                 As Double          'N * Y, low part
    Dim LogH                As Double          'Minus the sum of the deviances, high part
    Dim LogL                As Double          'Minus the sum of the deviances, low part
    Dim SmallLog            As Double          'Terms of the logarithm other than the deviances
    Dim LargePart           As Double          'Exponential of the high part
    Dim SmallPart           As Double          'Exponential of the rest
    Dim SmallestMean        As Double          'The smaller of the two means

'------------------------------------------------------------------------------
' FORM THE MEANS
'------------------------------------------------------------------------------
    'Leave the shapes whose quotients can underflow to the caller
        If A < PROB_BD0_RATIO_MIN Or B < PROB_BD0_RATIO_MIN Then Exit Function
    'Take the smaller argument as given and the other as one minus it
        If X <= Y Then
            XH = X
            XL = 0#
            PROB_BP_Sum 1#, -X, YH, YL
        Else
            YH = Y
            YL = 0#
            PROB_BP_Sum 1#, -Y, XH, XL
        End If
    'Form the shape sum and the two means with their rounding errors
        PROB_BP_Sum A, B, NH, NL
        PROB_BP_Mul NH, NL, XH, XL, MXH, MXL
        PROB_BP_Mul NH, NL, YH, YL, MYH, MYL
    'Take Lambda from the smaller argument, whose mean is the sharper
        If X <= Y Then
            Lambda = (A - MXH) - MXL
        Else
            Lambda = (MYH - B) + MYL
        End If
    'Below the range of the pair logarithm only the scaled pair answers
        SmallestMean = MXH
        If MYH < SmallestMean Then SmallestMean = MYH
        If SmallestMean < PROB_BD0_RATIO_MIN Then
            PROB_TryBetaCommonFactor = PROB_TryBetaTailFactor(XH, XL, YH, YL, A, B, Factor)
            Exit Function
        End If

'------------------------------------------------------------------------------
' FORM THE LOGARITHM
'------------------------------------------------------------------------------
    'Add the two deviances and keep the error of the sum
        PROB_BP_Sum -PROB_BetaMeanDeviance(A, MXH, MXL), -PROB_BetaMeanDeviance(B, MYH, MYL), LogH, LogL
    'Add the terms that stay small
        SmallLog = 0.5 * Log(A * (B / NH)) - PROB_HALF_LOG_TWO_PI _
            - PROB_StirlingError(A) - PROB_StirlingError(B) + PROB_StirlingError(NH)
        SmallLog = SmallLog + LogL

'------------------------------------------------------------------------------
' TAKE THE PAIR IN THE FAR TAIL
'------------------------------------------------------------------------------
    'Exp multiplies the rounding of its argument by the size of the argument;
    'from this size carry the whole logarithm as a pair of Doubles
        If LogH + SmallLog <= -PROB_IBETA_PAIR_MIN_LOG Then
            If PROB_TryBetaTailFactor(XH, XL, YH, YL, A, B, Factor) Then
                PROB_TryBetaCommonFactor = True
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the large and the small part apart
        If Not PROB_TryExp(LogH, LargePart) Then Exit Function
        If Not PROB_TryExp(SmallLog, SmallPart) Then Exit Function
        Factor = LargePart * SmallPart
        PROB_TryBetaCommonFactor = True

End Function

Private Function PROB_TryBetaTailFactor( _
    ByVal XH As Double, _
    ByVal XL As Double, _
    ByVal YH As Double, _
    ByVal YL As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Factor As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'               COMMON FACTOR OF THE INCOMPLETE BETA FROM A PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   Computes X^A * Y^B / Beta(A, B) with its logarithm held as a pair of
'   Doubles
'
' WHY THIS EXISTS
'   In one Double a logarithm of size L gives the factor a relative error of
'   about L units of rounding, whatever comes before. PROB_TryBetaCorePair
'   removes that, but its logarithm of a ratio starts at 1E-100: with a
'   shape between 1/2 and 3 the far tail lies below it
'
' INPUTS
'   XH
'     High part of X
'
'   XL
'     Low part of X; zero where X is the smaller argument
'
'   YH
'     High part of Y = 1 - X
'
'   YL
'     Low part of Y; zero where Y is the smaller argument
'
'   A
'     First shape, positive
'
'   B
'     Second shape, positive
'
'   Factor
'     Receives the common factor
'
' RETURNS
'   TRUE with Factor set. FALSE, with Factor unchanged, when
'   PROB_TryBetaCorePair declines or the exponential overflows
'
' BEHAVIOR
'   - Multiplies the smaller argument by PROB_IBETA_SCALE, exactly, until its
'     mean is at least PROB_BD0_RATIO_MIN
'   - Takes the logarithm at the scaled argument from PROB_TryBetaCorePair
'   - Subtracts Shape * Bits * Log(2), in pairs, for the scaling
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   PROB_TryBetaCorePair, PROB_BP_Mul, PROB_BP_Add, PROB_TryExpPair
'
' NOTES
'   PROB_TryBetaCorePair returns the logarithm of the density without -Log(X)
'   and -Log(Y), which is the logarithm of this factor. A scaled mean is
'   below 1E-42, so what the scaling adds to the deviance does not count
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Bits                As Double          'Binary exponent of the scaling applied
    Dim Shape               As Double          'Shape of the scaled argument
    Dim LogH                As Double          'Logarithm of the factor, high part
    Dim LogL                As Double          'Logarithm of the factor, low part
    Dim ShiftH              As Double          'Logarithm of the scaling, high part
    Dim ShiftL              As Double          'Logarithm of the scaling, low part
    Dim Value               As Double          'Factor

'------------------------------------------------------------------------------
' SCALE A TINY ARGUMENT
'------------------------------------------------------------------------------
    'Bring the mean of the smaller argument into the range of the logarithm
        If XH <= YH Then
            Shape = A
            Do While (A + B) * XH < PROB_BD0_RATIO_MIN
                XH = XH * PROB_IBETA_SCALE
                Bits = Bits + PROB_IBETA_SCALE_BITS
            Loop
        Else
            Shape = B
            Do While (A + B) * YH < PROB_BD0_RATIO_MIN
                YH = YH * PROB_IBETA_SCALE
                Bits = Bits + PROB_IBETA_SCALE_BITS
            Loop
        End If

'------------------------------------------------------------------------------
' FORM THE LOGARITHM
'------------------------------------------------------------------------------
    'Take the logarithm as a pair and remove the scaling from it
        If Not PROB_TryBetaCorePair(XH, XL, YH, YL, A, B, LogH, LogL) Then Exit Function
        If Bits > 0# Then
            PROB_BP_Mul Shape, 0#, -Bits, 0#, ShiftH, ShiftL
            PROB_BP_Mul ShiftH, ShiftL, PROB_BP_LOG_TWO_HIGH, PROB_BP_LOG_TWO_LOW, ShiftH, ShiftL
            PROB_BP_Add LogH, LogL, ShiftH, ShiftL, LogH, LogL
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        If Not PROB_TryExpPair(LogH, LogL, Value) Then Exit Function
        Factor = Value
        PROB_TryBetaTailFactor = True

End Function

Private Function PROB_BetaMeanDeviance( _
    ByVal Shape As Double, _
    ByVal MeanH As Double, _
    ByVal MeanL As Double) _
    As Double
'
'------------------------------------------------------------------------------
'                  DEVIANCE AT A MEAN WITH ITS ROUNDING ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Computes Shape * Log(Shape / M) + M - Shape at M = MeanH + MeanL
'
' WHY THIS EXISTS
'   PROB_TryDeviancePart takes the mean as one Double and leaves its series
'   at a tenth, where the direct form is a difference of two terms several
'   times its size. Here the series holds to a half, with a few more terms,
'   and keeps its digits
'
' INPUTS
'   Shape
'     Observed part, positive
'
'   MeanH
'     Expected part, positive, high part
'
'   MeanL
'     Rounding error of the expected part
'
' RETURNS
'   The deviance
'
' BEHAVIOR
'   - Below PROB_IBETA_SERIES_LIMIT: Loader's series in odd powers of
'     (Shape - M) / (Shape + M)
'   - Beyond it: one logarithm of the ratio
'   - Adds (1 - Shape / MeanH) * MeanL
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   Beyond a half the two terms of the direct form are of the size of the
'   deviance, and nothing cancels. The caller keeps both arguments at
'   PROB_BD0_RATIO_MIN or more, so the ratio is a Double
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Difference          As Double          'Shape - MeanH
    Dim SumParts            As Double          'Shape + MeanH
    Dim V                   As Double          'Scaled difference
    Dim V2                  As Double          'V squared
    Dim Ej                  As Double          'Series numerator
    Dim Term                As Double          'Current series term
    Dim SumValue            As Double          'Current series sum
    Dim NewSum              As Double          'Updated series sum
    Dim ScaleValue          As Double          'Convergence scale
    Dim I                   As Long            'Term index

'------------------------------------------------------------------------------
' FORM THE DEVIANCE
'------------------------------------------------------------------------------
    'Sum the series near equality, or take the direct form
        Difference = Shape - MeanH
        SumParts = Shape + MeanH
        If Abs(Difference) < PROB_IBETA_SERIES_LIMIT * SumParts Then
            V = Difference / SumParts
            V2 = V * V
            SumValue = Difference * V
            Ej = 2# * Shape * V
            For I = 1 To PROB_BD0_MAX_ITER
                Ej = Ej * V2
                Term = Ej / (2# * I + 1#)
                NewSum = SumValue + Term
                ScaleValue = Abs(NewSum)
                If ScaleValue < 1# Then ScaleValue = 1#
                If NewSum = SumValue Or Abs(Term) <= PROB_MACH_EPS * ScaleValue Then
                    SumValue = NewSum
                    Exit For
                End If
                SumValue = NewSum
            Next I
        Else
            SumValue = Shape * Log(Shape / MeanH) - Difference
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Carry the rounding error of the mean to first order
        PROB_BetaMeanDeviance = SumValue + MeanL * (1# - Shape / MeanH)

End Function

Private Function PROB_TryBetaLambdaFraction( _
    ByVal A As Double, _
    ByVal B As Double, _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal Lambda As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                  CONTINUED FRACTION OF DIDONATO AND MORRIS
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates the fraction whose product with X^A * Y^B / Beta(A, B) is
'   I_X(A, B), for X below the mean
'
' WHY THIS EXISTS
'   Its first denominator is A * (Lambda + 1) / (A + 1), a positive number
'   taken from Lambda. That of PROB_TryBetaContinuedFraction is
'   1 - (A + B) * X / (A + 1), which cancels next to the change of
'   orientation
'
' INPUTS
'   A
'     First shape, positive
'
'   B
'     Second shape, positive
'
'   X
'     Argument, below (A + 1) / (A + B + 2)
'
'   Y
'     Its complement
'
'   Lambda
'     A - (A + B) * X; above -1 for these arguments
'
'   Result
'     Receives the value
'
' RETURNS
'   TRUE with Result set; FALSE when PROB_BETA_MAX_ITER steps did not
'   converge
'
' BEHAVIOR
'   - With D = A + 2 * N - 1 and R = N * (B - N) * X / D, step N adds
'       Alpha = ((A + N - 1) / D) * (A + B + N - 1) * X * R
'       Beta = N + R + ((A + N) / (D + 2)) * (Lambda + 1 + N * (1 + Y))
'   - The ratio (A + N) / (D + 2) serves step N and the next one
'   - The recurrence divides by each denominator, so nothing overflows
'   - Stops when a step changes the value by at most
'     PROB_IBETA_LAMBDA_STOP, relatively
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   A. R. DiDonato and A. H. Morris, Algorithm 708, ACM Transactions on
'   Mathematical Software 18 (1992) 360-373. Written from the published
'   coefficients, not from a published implementation
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ShapeSum            As Double          'A + B
    Dim OnePlusY            As Double          '1 + Y
    Dim LambdaOne           As Double          'Lambda + 1
    Dim D                   As Double          'A + 2 * N - 1
    Dim Ratio               As Double          '(A + N - 1) / D
    Dim NextRatio           As Double          '(A + N) / (D + 2)
    Dim R                   As Double          'N * (B - N) * X / D
    Dim Alpha               As Double          'Partial numerator
    Dim Beta                As Double          'Partial denominator
    Dim P0                  As Double          'Previous numerator, scaled
    Dim P1                  As Double          'Current numerator, scaled
    Dim Q0                  As Double          'Previous denominator, scaled
    Dim ScaleBy             As Double          'Reciprocal of the new denominator
    Dim NewValue            As Double          'Value after the step
    Dim N                   As Long            'Step index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Form the constants and the first convergent
        ShapeSum = A + B
        OnePlusY = 1# + Y
        LambdaOne = Lambda + 1#
        D = A + 1#
        Ratio = A / D
        Q0 = 1# / (Ratio * LambdaOne)
        P1 = Q0

'------------------------------------------------------------------------------
' ITERATE
'------------------------------------------------------------------------------
    'Add one pair of coefficients at each step
        For N = 1 To PROB_BETA_MAX_ITER
            R = N * (B - N) * X / D
            Alpha = Ratio * ((ShapeSum + (N - 1#)) * X) * R
            D = D + 2#
            NextRatio = (A + N) / D
            Beta = N + R + NextRatio * (LambdaOne + N * OnePlusY)
            Ratio = NextRatio
            ScaleBy = 1# / (Beta + Alpha * Q0)
            NewValue = (Beta * P1 + Alpha * P0) * ScaleBy
            If Abs(NewValue - P1) <= PROB_IBETA_LAMBDA_STOP * NewValue Then
                Result = NewValue
                PROB_TryBetaLambdaFraction = True
                Exit Function
            End If
            P0 = P1 * ScaleBy
            Q0 = ScaleBy
            P1 = NewValue
        Next N

End Function

Private Function PROB_TryBetaRegularizedPair( _
    ByVal XH As Double, _
    ByVal XL As Double, _
    ByVal YH As Double, _
    ByVal YL As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                     INCOMPLETE BETA FROM PAIR ARGUMENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Computes the regularized incomplete beta function I_X(A, B) with both
'   arguments, the logarithm of its factor and its continued fraction
'   carried as pairs of Doubles
'
' WHY THIS EXISTS
'   At large shapes the continued fraction in one Double stops moving before
'   it has reached its limit, and the factor X^A * Y^B / Beta(A, B) is taken
'   at arguments whose rounding the shape multiplies. Excel is closer there
'   (#495)
'
' INPUTS
'   XH
'     Argument, high part
'
'   XL
'     Argument, low part
'
'   YH
'     Complement of the argument, high part
'
'   YL
'     Complement of the argument, low part
'
'   A
'     First shape, positive
'
'   B
'     Second shape, positive
'
'   Result
'     Receives I_X(A, B), in the closed unit interval
'
' RETURNS
'   TRUE with Result set. FALSE, with Result not to be used, when the pair
'   route does not apply; the caller then takes its route in one Double
'
' BEHAVIOR
'   - Returns FALSE with a shape outside PROB_BD0_RATIO_MIN to
'     PROB_BD0_RATIO_MAX, or where a pair procedure declines
'   - Takes the logarithm of the factor as a pair: the Loader logarithm of
'     the Beta density without its two logarithms
'   - Below the mean returns factor * fraction(A, B; X) / A; from the mean,
'     one minus factor * fraction(B, A; Y) / B
'   - Clamps the result to the closed unit interval
'
' ERROR POLICY
'   Raises nothing: the pair procedures report through their return value
'
' DEPENDENCIES
'   PROB_TryBetaCorePair, PROB_TryBetaContinuedFractionPair, PROB_TryExpPair
'
' NOTES
'   The caller keeps the edges X <= 0 and Y <= 0 and decides where this
'   route is taken
'
' UPDATED
'   2026-11-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogH                As Double          'Logarithm of the factor, high part
    Dim LogL                As Double          'Logarithm of the factor, low part
    Dim Factor              As Double          'Factor X^A * Y^B / Beta(A, B)
    Dim Fraction            As Double          'Continued fraction
    Dim Value               As Double          'Working result

'------------------------------------------------------------------------------
' FORM THE FACTOR
'------------------------------------------------------------------------------
    'Leave the extreme shapes to the caller
        If A < PROB_BD0_RATIO_MIN Or A > PROB_BD0_RATIO_MAX Then Exit Function
        If B < PROB_BD0_RATIO_MIN Or B > PROB_BD0_RATIO_MAX Then Exit Function
    'Take the logarithm of the factor as a pair and exponentiate it
        If Not PROB_TryBetaCorePair(XH, XL, YH, YL, A, B, LogH, LogL) Then
            Exit Function
        End If
        If Not PROB_TryExpPair(LogH, LogL, Factor) Then Exit Function

'------------------------------------------------------------------------------
' EVALUATE THE CONTINUED FRACTION
'------------------------------------------------------------------------------
    'Use the direct fraction below the mean and the reflected one from it
        If XH < (A + 1#) / (A + B + 2#) Then
            If Not PROB_TryBetaContinuedFractionPair(A, B, XH, XL, Fraction) Then
                Exit Function
            End If
            Value = Factor * Fraction / A
        Else
            If Not PROB_TryBetaContinuedFractionPair(B, A, YH, YL, Fraction) Then
                Exit Function
            End If
            Value = 1# - Factor * Fraction / B
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Clamp small numerical overshoots at the closed unit interval
        If Value < 0# Then Value = 0#
        If Value > 1# Then Value = 1#
    'Return the regularized value and report success
        Result = Value
        PROB_TryBetaRegularizedPair = True

End Function

Public Function PROB_TryFBetaPair( _
    ByVal X As Double, _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    ByVal UpperTail As Boolean, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                   F TAIL FROM THE INCOMPLETE BETA IN PAIRS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the F cumulative probability, or the survival probability with
'   UpperTail, at large degrees of freedom, with the two beta arguments
'   formed as pairs of Doubles
'
' WHY THIS EXISTS
'   The F probabilities are an incomplete beta at U = r / (1 + r),
'   r = X * d1 / d2. Formed through an exponential and rounded, U and
'   V = 1 / (1 + r) carry a rounding that large shapes multiply (#495)
'
' INPUTS
'   X
'     Argument, positive
'
'   DegreesFreedom1
'     Numerator degrees of freedom, positive
'
'   DegreesFreedom2
'     Denominator degrees of freedom, positive
'
'   UpperTail
'     FALSE for P(F <= X), TRUE for P(F > X)
'
'   Result
'     Receives the probability
'
' RETURNS
'   TRUE with Result set. FALSE, with Result not to be used, when the pair
'   route does not apply; the caller then takes its logarithmic form
'
' BEHAVIOR
'   - Returns FALSE with (d1 + d2) / 2 below PROB_IBETA_PAIR_MIN_SHAPE
'   - Returns FALSE with an argument, or the ratio r, outside
'     PROB_BD0_RATIO_MIN to PROB_BD0_RATIO_MAX
'   - Forms r, U and V as pairs
'   - Returns I_U(d1 / 2, d2 / 2), or I_V(d2 / 2, d1 / 2) with UpperTail,
'     from PROB_TryBetaRegularizedPair
'
' ERROR POLICY
'   Raises nothing: the range is checked before any pair operation
'
' DEPENDENCIES
'   PROB_TryBetaRegularizedPair, PROB_BP_Add, PROB_BP_Mul, PROB_BP_Div,
'   PROB_IsFinite
'
' NOTES
'   The caller keeps the validation, the envelope and X <= 0
'
' UPDATED
'   2026-11-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Ratio               As Double          'r = X * d1 / d2, as a Double, for the range check
    Dim RH                  As Double          'r, high part
    Dim RL                  As Double          'r, low part
    Dim OnePlusH            As Double          '1 + r, high part
    Dim OnePlusL            As Double          '1 + r, low part
    Dim UH                  As Double          'U = r / (1 + r), high part
    Dim UL                  As Double          'U, low part
    Dim VH                  As Double          'V = 1 / (1 + r), high part
    Dim VL                  As Double          'V, low part

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the smaller shapes to the caller
        If 0.5 * DegreesFreedom1 + 0.5 * DegreesFreedom2 < PROB_IBETA_PAIR_MIN_SHAPE Then
            Exit Function
        End If
    'Leave the edges and the extreme magnitudes to the caller
        If Not PROB_IsFinite(X) Then Exit Function
        If X < PROB_BD0_RATIO_MIN Or X > PROB_BD0_RATIO_MAX Then Exit Function
        If DegreesFreedom1 < PROB_BD0_RATIO_MIN Or DegreesFreedom1 > PROB_BD0_RATIO_MAX Then
            Exit Function
        End If
        If DegreesFreedom2 < PROB_BD0_RATIO_MIN Or DegreesFreedom2 > PROB_BD0_RATIO_MAX Then
            Exit Function
        End If
    'Leave an extreme ratio to the caller: the three magnitudes cannot overflow it
        Ratio = X / DegreesFreedom2
        Ratio = Ratio * DegreesFreedom1
        If Ratio < PROB_BD0_RATIO_MIN Or Ratio > PROB_BD0_RATIO_MAX Then Exit Function

'------------------------------------------------------------------------------
' FORM THE BETA ARGUMENTS
'------------------------------------------------------------------------------
    'Form r = X * d1 / d2 as a pair
        PROB_BP_Mul X, 0#, DegreesFreedom1, 0#, RH, RL
        PROB_BP_Div RH, RL, DegreesFreedom2, 0#, RH, RL
    'Form U = r / (1 + r) and V = 1 / (1 + r) as pairs
        PROB_BP_Add 1#, 0#, RH, RL, OnePlusH, OnePlusL
        PROB_BP_Div RH, RL, OnePlusH, OnePlusL, UH, UL
        PROB_BP_Div 1#, 0#, OnePlusH, OnePlusL, VH, VL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Evaluate the incomplete beta, reflected for the upper tail
        If UpperTail Then
            PROB_TryFBetaPair = PROB_TryBetaRegularizedPair(VH, VL, UH, UL, _
                0.5 * DegreesFreedom2, 0.5 * DegreesFreedom1, Result)
        Else
            PROB_TryFBetaPair = PROB_TryBetaRegularizedPair(UH, UL, VH, VL, _
                0.5 * DegreesFreedom1, 0.5 * DegreesFreedom2, Result)
        End If

End Function

Public Function PROB_TryBetaContinuedFraction( _
    ByVal A As Double, _
    ByVal B As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String, _
    Optional ByVal StopEps As Double = PROB_NUM_EPS) _
    As Boolean
'
'==============================================================================
' PROB_TryBetaContinuedFraction
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates the incomplete beta continued fraction by the modified Lentz
'   method.
'
' PRECONDITION
'   A > 0, B > 0, 0 < X < 1, and X < (A + 1) / (A + B + 2).
'
' INPUTS
'   StopEps
'     The fraction stops when a term changes it by at most this, relatively.
'     Omitted, it is PROB_NUM_EPS; the beta inverse passes a tighter one
'     (#359).
'
' RETURNS
'   Boolean
'     TRUE  => Result holds the continued-fraction value.
'     FALSE => PROB_BETA_MAX_ITER was exhausted without meeting StopEps.
'              Result is left unchanged; a partial sum is never returned.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Qab                 As Double          'A + B
    Dim Qap                 As Double          'A + 1
    Dim Qam                 As Double          'A - 1
    Dim c                   As Double          'Lentz c accumulator
    Dim D                   As Double          'Lentz d accumulator
    Dim h                   As Double          'Continued-fraction value
    Dim Aa                  As Double          'Coefficient
    Dim Del                 As Double          'Multiplicative increment
    Dim M                   As Long            'Iteration index
    Dim M2                  As Long            '2 * iteration index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Initialize constants
        Qab = A + B
        Qap = A + 1#
        Qam = A - 1#

    'Initialize Lentz's method
        c = 1#
        D = 1# - Qab * X / Qap

        If Abs(D) < PROB_FPMIN Then D = PROB_FPMIN

        D = 1# / D
        h = D

'------------------------------------------------------------------------------
' ITERATE CONTINUED FRACTION
'------------------------------------------------------------------------------
    'Loop over continued-fraction terms
        For M = 1 To PROB_BETA_MAX_ITER
            M2 = 2 * M

            'Even step
                Aa = M * (B - M) * X / ((Qam + M2) * (A + M2))

                D = 1# + Aa * D
                If Abs(D) < PROB_FPMIN Then D = PROB_FPMIN

                c = 1# + Aa / c
                If Abs(c) < PROB_FPMIN Then c = PROB_FPMIN

                D = 1# / D
                h = h * D * c

            'Odd step
                Aa = -(A + M) * (Qab + M) * X / ((A + M2) * (Qap + M2))

                D = 1# + Aa * D
                If Abs(D) < PROB_FPMIN Then D = PROB_FPMIN

                c = 1# + Aa / c
                If Abs(c) < PROB_FPMIN Then c = PROB_FPMIN

                D = 1# / D
                Del = D * c
                h = h * Del

            'Return on convergence
                If Abs(Del - 1#) <= StopEps Then
                    Result = h
                    PROB_TryBetaContinuedFraction = True
                    Exit Function
                End If
        Next M

'------------------------------------------------------------------------------
' REPORT NON-CONVERGENCE
'------------------------------------------------------------------------------
    'Never return a partial sum
        FailMsg = "Incomplete beta continued fraction failed to converge in " & _
                  PROB_BETA_MAX_ITER & " iterations for A = " & A & ", B = " & B
End Function

Private Sub PROB_BP_Sum( _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef S As Double, _
    ByRef E As Double)
'
'==============================================================================
' PROB_BP_Sum
'------------------------------------------------------------------------------
' PURPOSE
'   Error-free sum of two Doubles: S + E = A + B exactly. The scalar form of
'   PROB_DD_PV2_Sum, for the pair continued fraction of the beta inverse (#35).
'==============================================================================
'
    Dim V                   As Double          'Virtual addend
    Dim AV                  As Double          'Recovered A
    Dim AR                  As Double          'Roundoff of A
    Dim BR                  As Double          'Roundoff of B

    S = A + B
    V = S - A
    AV = S - V
    AR = A - AV
    BR = B - V
    E = AR + BR
End Sub

Private Sub PROB_BP_Add( _
    ByVal AH As Double, _
    ByVal AL As Double, _
    ByVal BH As Double, _
    ByVal BL As Double, _
    ByRef RH As Double, _
    ByRef RL As Double)
'
'==============================================================================
' PROB_BP_Add
'------------------------------------------------------------------------------
' PURPOSE
'   Sum of two pairs of Doubles, in the operation order of PROB_DD_PV2_Add.
'   Inputs are passed by value, so a result may overwrite an operand.
'==============================================================================
'
    Dim S                   As Double          'High sum
    Dim E                   As Double          'Its roundoff
    Dim T                   As Double          'Low sum
    Dim F                   As Double          'Its roundoff

    PROB_BP_Sum AH, BH, S, E
    PROB_BP_Sum AL, BL, T, F
    E = E + T
    PROB_BP_Sum S, E, S, E
    E = E + F
    PROB_BP_Sum S, E, RH, RL
End Sub

Private Sub PROB_BP_Mul( _
    ByVal AH As Double, _
    ByVal AL As Double, _
    ByVal BH As Double, _
    ByVal BL As Double, _
    ByRef RH As Double, _
    ByRef RL As Double)
'
'==============================================================================
' PROB_BP_Mul
'------------------------------------------------------------------------------
' PURPOSE
'   Product of two pairs of Doubles, in the operation order of
'   PROB_DD_PV2_Mul: Dekker's split product of the high parts, then the three
'   cross terms. The order of the operands matters at the last bit.
'==============================================================================
'
    Dim CA                  As Double          'Split multiple of AH
    Dim CB                  As Double          'Split multiple of BH
    Dim HA                  As Double          'High half of AH
    Dim HB                  As Double          'High half of BH
    Dim LA                  As Double          'Low half of AH
    Dim LB                  As Double          'Low half of BH
    Dim P                   As Double          'Rounded product
    Dim E                   As Double          'Accumulated error
    Dim T                   As Double          'Working term

    P = AH * BH
    CA = 134217729# * AH
    CB = 134217729# * BH
    T = CA - AH
    HA = CA - T
    T = CB - BH
    HB = CB - T
    LA = AH - HA
    LB = BH - HB
    T = HA * HB
    E = T - P
    T = HA * LB
    E = E + T
    T = LA * HB
    E = E + T
    T = LA * LB
    E = E + T
    T = AH * BL
    E = E + T
    T = AL * BH
    E = E + T
    T = AL * BL
    E = E + T
    PROB_BP_Sum P, E, RH, RL
End Sub

Private Sub PROB_BP_Div( _
    ByVal AH As Double, _
    ByVal AL As Double, _
    ByVal BH As Double, _
    ByVal BL As Double, _
    ByRef RH As Double, _
    ByRef RL As Double)
'
'==============================================================================
' PROB_BP_Div
'------------------------------------------------------------------------------
' PURPOSE
'   Quotient of two pairs of Doubles, in the operation order of
'   PROB_DD_PV2_Div: the quotient of the high parts, corrected twice by the
'   high part of the remainder. The caller ensures BH is not zero.
'==============================================================================
'
    Dim QH                  As Double          'Quotient, high part
    Dim QL                  As Double          'Quotient, low part
    Dim PH                  As Double          'Quotient times divisor, high
    Dim PL                  As Double          'Quotient times divisor, low
    Dim T                   As Double          'Correction
    Dim J                   As Long            'Correction index

    QH = AH / BH
    QL = 0#
    For J = 1 To 2
        PROB_BP_Mul QH, QL, BH, BL, PH, PL
        PROB_BP_Add AH, AL, -PH, -PL, PH, PL
        T = PH / BH
        PROB_BP_Add QH, QL, T, 0#, QH, QL
    Next J
    RH = QH
    RL = QL
End Sub

Private Function PROB_BP_InRange( _
    ByVal VH As Double, _
    ByVal VL As Double) _
    As Boolean
'
'==============================================================================
' PROB_BP_InRange
'------------------------------------------------------------------------------
' PURPOSE
'   TRUE when both parts of a pair are finite and at most 1E100 in size: the
'   range in which the pair continued fraction was studied (#35).
'==============================================================================
'
    If Not PROB_IsFinite(VH) Then Exit Function
    If Not PROB_IsFinite(VL) Then Exit Function
    If Abs(VH) > 1E+100 Then Exit Function
    If Abs(VL) > 1E+100 Then Exit Function
    PROB_BP_InRange = True
End Function

Private Function PROB_TryLogRatioPair( _
    ByVal X As Double, _
    ByVal MeanH As Double, _
    ByVal MeanL As Double, _
    ByRef LogH As Double, _
    ByRef LogL As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'              FORM THE LOGARITHM OF A RATIO AS A PAIR OF DOUBLES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(X / Mean) as a pair of Doubles, for a Double X and a mean
'   that is itself a pair
'
' WHY THIS EXISTS
'   The pair deviance and the densities that carry a large logarithm to
'   their exponential need Log(X / Mean) to far below one unit of a Double
'   (#498, #501). Log returns one Double
'
' INPUTS
'   X
'     Numerator, a Double
'
'   MeanH
'     High part of the denominator
'
'   MeanL
'     Low part of the denominator; zero when it is a Double
'
'   LogH
'     Receives the high part of the logarithm
'
'   LogL
'     Receives the low part of the logarithm
'
' RETURNS
'   TRUE with the pair set. FALSE, with the pair untouched, when X or the
'   mean is outside PROB_BD0_RATIO_MIN to PROB_BD0_RATIO_MAX or not finite,
'   or when the series does not settle
'
' BEHAVIOR
'   - Scales X by a power of two so that it is within a factor Sqr(2) of the
'     mean; the scaling is exact
'   - Forms W = (S - Mean) / (S + Mean) in pairs, and
'     Log(X / Mean) = K * Log(2) + 2 * (W + W^3 / 3 + W^5 / 5 + ...)
'   - At X = Mean, W is zero and so is the logarithm
'
' ERROR POLICY
'   Raises nothing: every operation stays inside the guarded range
'
' DEPENDENCIES
'   PROB_BP_Add, PROB_BP_Mul, PROB_BP_Div, PROB_IsFinite
'
' NOTES
'   Every operation of the pair arithmetic is stored in a Double: VBA keeps
'   64-bit intermediates inside an expression, and the error-free transforms
'   do not survive them
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Exponent            As Long            'K, the power of two that scales X
    Dim StepIdx             As Long            'Scaling step index
    Dim TermIdx             As Long            'Series term index
    Dim Scaled              As Double          'S = X / 2^K
    Dim NumH                As Double          'S - Mean, high part
    Dim NumL                As Double          'S - Mean, low part
    Dim DenH                As Double          'S + Mean, high part
    Dim DenL                As Double          'S + Mean, low part
    Dim WH                  As Double          'W, high part
    Dim WL                  As Double          'W, low part
    Dim W2H                 As Double          'W squared, high part
    Dim W2L                 As Double          'W squared, low part
    Dim PowH                As Double          'Current odd power of W, high part
    Dim PowL                As Double          'Current odd power of W, low part
    Dim TermH               As Double          'Current series term, high part
    Dim TermL               As Double          'Current series term, low part
    Dim SumH                As Double          'Series sum, high part
    Dim SumL                As Double          'Series sum, low part
    Dim ShiftH              As Double          'K * Log(2), high part
    Dim ShiftL              As Double          'K * Log(2), low part
    Dim Settled             As Boolean         'TRUE once the series has settled

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave arguments outside the guarded range to the caller
        If Not PROB_IsFinite(X) Then Exit Function
        If Not PROB_IsFinite(MeanH) Then Exit Function
        If Not PROB_IsFinite(MeanL) Then Exit Function
        If X < PROB_BD0_RATIO_MIN Or X > PROB_BD0_RATIO_MAX Then Exit Function
        If MeanH < PROB_BD0_RATIO_MIN Or MeanH > PROB_BD0_RATIO_MAX Then Exit Function

'------------------------------------------------------------------------------
' SCALE X TOWARDS THE MEAN
'------------------------------------------------------------------------------
    'Take the power of two nearest to the ratio
        Exponent = CLng(Log(X / MeanH) / Log(2#))
    'Divide or multiply by two, exactly, that many times
        Scaled = X
        If Exponent > 0 Then
            For StepIdx = 1 To Exponent
                Scaled = Scaled * 0.5
            Next StepIdx
        ElseIf Exponent < 0 Then
            For StepIdx = 1 To -Exponent
                Scaled = Scaled * 2#
            Next StepIdx
        End If

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE RATIO
'------------------------------------------------------------------------------
    'Form W = (S - Mean) / (S + Mean)
        PROB_BP_Add Scaled, 0#, -MeanH, -MeanL, NumH, NumL
        PROB_BP_Add Scaled, 0#, MeanH, MeanL, DenH, DenL
        PROB_BP_Div NumH, NumL, DenH, DenL, WH, WL
        PROB_BP_Mul WH, WL, WH, WL, W2H, W2L
    'Sum W + W^3 / 3 + W^5 / 5 + ... until a term no longer counts
        SumH = WH
        SumL = WL
        PowH = WH
        PowL = WL
        Settled = False
        For TermIdx = 1 To PROB_BP_ATANH_MAX_TERMS
            PROB_BP_Mul PowH, PowL, W2H, W2L, PowH, PowL
            PROB_BP_Div PowH, PowL, 2# * CDbl(TermIdx) + 1#, 0#, TermH, TermL
            PROB_BP_Add SumH, SumL, TermH, TermL, SumH, SumL
            If Abs(TermH) <= PROB_BP_ATANH_STOP * Abs(SumH) Then
                Settled = True
                Exit For
            End If
        Next TermIdx
        If Not Settled Then Exit Function
    'Add K * Log(2) to twice the sum
        PROB_BP_Mul CDbl(Exponent), 0#, PROB_BP_LOG_TWO_HIGH, PROB_BP_LOG_TWO_LOW, _
            ShiftH, ShiftL
        PROB_BP_Add 2# * SumH, 2# * SumL, ShiftH, ShiftL, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Report the logarithm as formed
        PROB_TryLogRatioPair = True

End Function

Private Function PROB_TryDeviancePair( _
    ByVal X As Double, _
    ByVal MeanH As Double, _
    ByVal MeanL As Double, _
    ByRef DevH As Double, _
    ByRef DevL As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                FORM THE LOADER DEVIANCE AS A PAIR OF DOUBLES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns bd0(X, Mean) = X * Log(X / Mean) + Mean - X as a pair of Doubles
'   whose sum is exact far below one unit of its high part
'
' WHY THIS EXISTS
'   A mass function or density is Exp of minus the deviance, so the absolute
'   error of the deviance is the relative error of the result. In one Double
'   a deviance of size D carries D * 2^-53, and between the mean and about
'   three times the mean it is also a difference of two larger numbers.
'   PROB_TryDeviancePart loses accuracy that way where Excel is closer
'   (#498)
'
' INPUTS
'   X
'     Observed count or shape, a Double
'
'   MeanH
'     High part of the mean
'
'   MeanL
'     Low part of the mean; zero when the mean is a Double
'
'   DevH
'     Receives the high part of the deviance
'
'   DevL
'     Receives the low part of the deviance
'
' RETURNS
'   TRUE with the pair set. FALSE, with the pair untouched, when X or the
'   mean is outside PROB_BD0_RATIO_MIN to PROB_BD0_RATIO_MAX or not finite,
'   or when the series of the logarithm does not settle; the caller then
'   takes PROB_TryDeviancePart
'
' BEHAVIOR
'   - Takes Log(X / Mean) as a pair from PROB_TryLogRatioPair
'   - Returns X * Log(X / Mean) + (Mean - X), in pairs
'   - One form serves every distance from the mean, X = Mean included, where
'     W is zero and the deviance is zero
'
' ERROR POLICY
'   Raises nothing: every operation stays inside the guarded range
'
' DEPENDENCIES
'   PROB_TryLogRatioPair, PROB_BP_Add, PROB_BP_Mul
'
' NOTES
'   Every operation of the pair arithmetic is stored in a Double: VBA keeps
'   64-bit intermediates inside an expression, and the error-free transforms
'   do not survive them. benchmark/deviance_pair_study holds the model, the
'   registration and the measurements
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogH                As Double          'Log(X / Mean), high part
    Dim LogL                As Double          'Log(X / Mean), low part
    Dim GapH                As Double          'Mean - X, high part
    Dim GapL                As Double          'Mean - X, low part

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE RATIO
'------------------------------------------------------------------------------
    'Take Log(X / Mean) as a pair; the range is validated there
        If Not PROB_TryLogRatioPair(X, MeanH, MeanL, LogH, LogL) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return X * Log(X / Mean) + (Mean - X)
        PROB_BP_Mul X, 0#, LogH, LogL, LogH, LogL
        PROB_BP_Add MeanH, MeanL, -X, 0#, GapH, GapL
        PROB_BP_Add LogH, LogL, GapH, GapL, DevH, DevL
        PROB_TryDeviancePair = True

End Function

Private Function PROB_TryExpPair( _
    ByVal LogH As Double, _
    ByVal LogL As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                   EXPONENTIATE A LOGARITHM HELD AS A PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Exp(LogH + LogL) as Exp(LogH) * (1 + LogL)
'
' RETURNS
'   TRUE with Result set; FALSE when Exp(LogH) overflows a Double
'
' NOTES
'   LogL is at most half a unit of LogH, so 1 + LogL stands for Exp(LogL) to
'   well below one unit of the result
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the high part and apply the low part as a factor
        If Not PROB_TryExp(LogH, Result) Then Exit Function
        Result = Result * (1# + LogL)
        PROB_TryExpPair = True

End Function

Public Function PROB_PairRouteNeeded( _
    ByVal LogValue As Double, _
    ByVal Shape As Double, _
    ByVal ShapeGate As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                        WHETHER A PAIR ROUTE IS NEEDED
'------------------------------------------------------------------------------
' PURPOSE
'   Says whether a mass function or density takes its pair route, from the
'   logarithm its route in one Double gave and from its shape
'
' WHY THIS EXISTS
'   The pair routes of #498, #501, #496 and #504 cost 7 to 32 times the route
'   in one Double. That route loses digits only as the logarithm of the
'   result and the shape grow; below both gates it is within 1E-13, and the
'   pair route buys nothing there (#513)
'
' INPUTS
'   LogValue
'     Logarithm of the mass or density from the route in one Double
'
'   Shape
'     The size the function's gate reads; zero for a function without one
'
'   ShapeGate
'     The function's shape gate, PROB_PAIR_GATE_SHAPE or
'     PROB_PAIR_GATE_SHAPE_SMALL
'
' RETURNS
'   TRUE when Abs(LogValue) >= PROB_PAIR_GATE_LOG or Shape >= ShapeGate
'
' BEHAVIOR
'   Compares; nothing else
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   PROB_PAIR_GATE_LOG
'
' NOTES
'   The gates are decisions taken on the map of
'   benchmark/pair_gate_study/PREREGISTRATION.md
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the pair route for a large logarithm or a large shape
        PROB_PairRouteNeeded = (Abs(LogValue) >= PROB_PAIR_GATE_LOG) Or (Shape >= ShapeGate)

End Function

Public Function PROB_TryPoissonMassPair( _
    ByVal K As Double, _
    ByVal Mean As Double, _
    ByRef Mass As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                COMPUTE THE POISSON MASS FROM A PAIR DEVIANCE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Poisson mass at K for a positive K and a positive Mean, with
'   the deviance carried as a pair of Doubles to the exponential
'
' WHY THIS EXISTS
'   The logarithm of the mass in one Double loses accuracy far from the
'   mean, where Excel is closer (#498)
'
' INPUTS
'   K
'     Event count, a positive integer held in a Double
'
'   Mean
'     Poisson mean, positive
'
'   Mass
'     Receives the mass
'
' RETURNS
'   TRUE with Mass set. FALSE, with Mass not to be used, when the pair route
'   does not apply; the caller then takes the logarithm in one Double
'
' BEHAVIOR
'   - Forms bd0(K, Mean) as a pair
'   - Adds the Stirling error, PROB_HALF_LOG_TWO_PI and Log(K) / 2, the
'     Doubles the one-Double route uses, to the pair
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryDeviancePair, PROB_TryExpPair, PROB_BP_Add, PROB_StirlingError
'
' NOTES
'   The caller handles K = 0 and a zero mean before it comes here
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim DevH                As Double          'bd0(K, Mean), high part
    Dim DevL                As Double          'bd0(K, Mean), low part
    Dim LogH                As Double          'Logarithm of the mass, high part
    Dim LogL                As Double          'Logarithm of the mass, low part
    Dim HalfLog             As Double          'Log(K) / 2

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the edges to the caller
        If Not (K > 0# And Mean > 0#) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE MASS
'------------------------------------------------------------------------------
    'Form the deviance as a pair
        If Not PROB_TryDeviancePair(K, Mean, 0#, DevH, DevL) Then Exit Function
    'Add the other terms of the logarithm to the pair
        HalfLog = 0.5 * Log(K)
        PROB_BP_Add -DevH, -DevL, -PROB_StirlingError(K), 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_HALF_LOG_TWO_PI, 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -HalfLog, 0#, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryPoissonMassPair = PROB_TryExpPair(LogH, LogL, Mass)

End Function

Private Function PROB_TryBinomialLogPair( _
    ByVal K As Double, _
    ByVal Trials As Double, _
    ByVal ProbH As Double, _
    ByVal ProbL As Double, _
    ByRef LogH As Double, _
    ByRef LogL As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'              FORM THE LOGARITHM OF THE BINOMIAL MASS AS A PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the logarithm of the Binomial mass at K for 0 < K < Trials, as a
'   pair of Doubles, for a success probability that is itself a pair
'
' WHY THIS EXISTS
'   The Binomial mass exponentiates this logarithm (#498), and the
'   Hypergeometric mass adds two of them and subtracts a third at a
'   probability n / N that is not a Double (#496). In one Double each term
'   loses accuracy far from the mean
'
' INPUTS
'   K
'     Success count, an integer held in a Double
'
'   Trials
'     Trial count, an integer held in a Double
'
'   ProbH
'     High part of the success probability
'
'   ProbL
'     Low part of the success probability; zero when it is a Double
'
'   LogH
'     Receives the high part of the logarithm
'
'   LogL
'     Receives the low part of the logarithm
'
' RETURNS
'   TRUE with the pair set. FALSE, with the pair not to be used, on an edge
'   (K = 0, K = Trials, a probability of zero or one) or when a deviance
'   cannot be formed as a pair
'
' BEHAVIOR
'   - Forms 1 - p, Trials * p and Trials * (1 - p) as pairs
'   - Forms bd0(K, Trials * p) and bd0(Trials - K, Trials * (1 - p)) as pairs
'   - Adds the three Stirling errors, PROB_HALF_LOG_TWO_PI and the half
'     logarithms, the Doubles PROB_DS_TryBinomialLogMass uses, to the pair
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryDeviancePair, PROB_BP_Add, PROB_BP_Mul, PROB_StirlingError
'
' NOTES
'   With a Double probability the pair operations reduce to those
'   PROB_TryBinomialMassPair had before this procedure was split out of it
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Failures            As Double          'Trials - K
    Dim QH                  As Double          '1 - p, high part
    Dim QL                  As Double          '1 - p, low part
    Dim NpH                 As Double          'Trials * p, high part
    Dim NpL                 As Double          'Trials * p, low part
    Dim NqH                 As Double          'Trials * (1 - p), high part
    Dim NqL                 As Double          'Trials * (1 - p), low part
    Dim DevKH               As Double          'bd0(K, Trials * p), high part
    Dim DevKL               As Double          'bd0(K, Trials * p), low part
    Dim DevJH               As Double          'bd0(Trials - K, Trials * (1 - p)), high part
    Dim DevJL               As Double          'bd0(Trials - K, Trials * (1 - p)), low part
    Dim HalfLogs            As Double          '(Log(K) + Log(Trials - K) - Log(Trials)) / 2

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the edges to the caller
        If Not (K > 0# And K < Trials) Then Exit Function
        If Not (ProbH > 0# And ProbH < 1#) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE MEANS AND THE DEVIANCES
'------------------------------------------------------------------------------
    'Form the failure count, exact for integers
        Failures = Trials - K
    'Form 1 - p and the two means as pairs
        PROB_BP_Add 1#, 0#, -ProbH, -ProbL, QH, QL
        PROB_BP_Mul Trials, 0#, ProbH, ProbL, NpH, NpL
        PROB_BP_Mul Trials, 0#, QH, QL, NqH, NqL
    'Form the two deviances as pairs
        If Not PROB_TryDeviancePair(K, NpH, NpL, DevKH, DevKL) Then Exit Function
        If Not PROB_TryDeviancePair(Failures, NqH, NqL, DevJH, DevJL) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add the other terms of the logarithm to the pair
        HalfLogs = 0.5 * (Log(K) + Log(Failures) - Log(Trials))
        PROB_BP_Add -DevKH, -DevKL, -DevJH, -DevJL, LogH, LogL
        PROB_BP_Add LogH, LogL, PROB_StirlingError(Trials), 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_StirlingError(K), 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_StirlingError(Failures), 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_HALF_LOG_TWO_PI, 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -HalfLogs, 0#, LogH, LogL
        PROB_TryBinomialLogPair = True

End Function

Public Function PROB_TryBinomialMassPair( _
    ByVal K As Double, _
    ByVal Trials As Double, _
    ByVal ProbSuccess As Double, _
    ByRef Mass As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                COMPUTE THE BINOMIAL MASS FROM PAIR DEVIANCES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Binomial mass at K for 0 < K < N and 0 < ProbSuccess < 1,
'   with both deviances and both means carried as pairs of Doubles
'
' WHY THIS EXISTS
'   The logarithm of the mass in one Double loses accuracy far from the
'   mean, where Excel is closer (#498). Besides the deviances, the means
'   N * p and N * (1 - p) lose accuracy when rounded to one Double
'
' INPUTS
'   K
'     Success count, an integer held in a Double
'
'   Trials
'     Trial count, an integer held in a Double
'
'   ProbSuccess
'     Success probability
'
'   Mass
'     Receives the mass
'
' RETURNS
'   TRUE with Mass set. FALSE, with Mass not to be used, when the pair route
'   does not apply; the caller then takes the logarithm in one Double
'
' BEHAVIOR
'   - Takes the logarithm of the mass as a pair from PROB_TryBinomialLogPair
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryBinomialLogPair, PROB_TryExpPair
'
' NOTES
'   The caller handles K = 0, K = N and a probability of zero or one before
'   it comes here
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogH                As Double          'Logarithm of the mass, high part
    Dim LogL                As Double          'Logarithm of the mass, low part

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE MASS
'------------------------------------------------------------------------------
    'Take the logarithm as a pair; the edges are refused there
        If Not PROB_TryBinomialLogPair(K, Trials, ProbSuccess, 0#, LogH, LogL) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryBinomialMassPair = PROB_TryExpPair(LogH, LogL, Mass)

End Function

Public Function PROB_TryHypergeometricMassPair( _
    ByVal K As Double, _
    ByVal SampleSize As Double, _
    ByVal Successes As Double, _
    ByVal Population As Double, _
    ByRef Mass As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'             COMPUTE THE HYPERGEOMETRIC MASS FROM PAIR LOGARITHMS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Hypergeometric mass at K where each of its three Binomial
'   terms is away from its edges, with the sampling fraction and the three
'   logarithms carried as pairs of Doubles to the exponential
'
' WHY THIS EXISTS
'   The mass is dbinom(K; S, p) * dbinom(n - K; N - S, p) / dbinom(n; N, p)
'   at p = n / N. With each logarithm in one Double and p rounded before any
'   of them sees it, the mass loses accuracy far from the mean, where Excel
'   is closer (#496)
'
' INPUTS
'   K
'     Sample successes, an integer held in a Double
'
'   SampleSize
'     Sample size n, an integer held in a Double
'
'   Successes
'     Population successes S, an integer held in a Double
'
'   Population
'     Population size N, an integer held in a Double
'
'   Mass
'     Receives the mass
'
' RETURNS
'   TRUE with Mass set. FALSE, with Mass not to be used, when the pair route
'   does not apply; the caller then takes the logarithm in one Double
'
' BEHAVIOR
'   - Returns FALSE unless 0 < K < S, 0 < n - K < N - S and 0 < n < N
'   - Forms p = n / N as a pair
'   - Takes the three Binomial logarithms as pairs, adds the first two and
'     subtracts the third, in pairs
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryBinomialLogPair, PROB_TryExpPair, PROB_BP_Add, PROB_BP_Div
'
' NOTES
'   benchmark/hypergeometric_pair_study holds the model, the registration
'   and the measurements
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ProbH               As Double          'p = n / N, high part
    Dim ProbL               As Double          'p = n / N, low part
    Dim FirstH              As Double          'Log dbinom(K; S, p), high part
    Dim FirstL              As Double          'Log dbinom(K; S, p), low part
    Dim SecondH             As Double          'Log dbinom(n - K; N - S, p), high part
    Dim SecondL             As Double          'Log dbinom(n - K; N - S, p), low part
    Dim ThirdH              As Double          'Log dbinom(n; N, p), high part
    Dim ThirdL              As Double          'Log dbinom(n; N, p), low part
    Dim LogH                As Double          'Logarithm of the mass, high part
    Dim LogL                As Double          'Logarithm of the mass, low part

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the edges of the third term to the caller; the first two are
    'refused where their logarithms are formed
        If Not (SampleSize > 0# And SampleSize < Population) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE MASS
'------------------------------------------------------------------------------
    'Form the sampling fraction as a pair
        PROB_BP_Div SampleSize, 0#, Population, 0#, ProbH, ProbL
    'Take the three Binomial logarithms as pairs
        If Not PROB_TryBinomialLogPair(K, Successes, ProbH, ProbL, FirstH, FirstL) Then
            Exit Function
        End If
        If Not PROB_TryBinomialLogPair(SampleSize - K, Population - Successes, _
            ProbH, ProbL, SecondH, SecondL) Then
            Exit Function
        End If
        If Not PROB_TryBinomialLogPair(SampleSize, Population, ProbH, ProbL, _
            ThirdH, ThirdL) Then
            Exit Function
        End If
    'Add the first two and subtract the third
        PROB_BP_Add FirstH, FirstL, SecondH, SecondL, LogH, LogL
        PROB_BP_Add LogH, LogL, -ThirdH, -ThirdL, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryHypergeometricMassPair = PROB_TryExpPair(LogH, LogL, Mass)

End Function

Public Function PROB_TryNegativeBinomialMassPair( _
    ByVal X As Double, _
    ByVal R As Double, _
    ByVal ProbSuccess As Double, _
    ByRef Mass As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'           COMPUTE THE NEGATIVE BINOMIAL MASS FROM PAIR LOGARITHMS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Negative Binomial mass at X failures before the R-th success,
'   for X > 0, with the Binomial logarithm and the logarithm of R / (R + X)
'   carried as pairs of Doubles to the exponential
'
' WHY THIS EXISTS
'   The mass is dbinom(R; R + X, p) * R / (R + X). With the Binomial
'   logarithm in one Double the mass loses accuracy far from the mean, where
'   Excel is closer (#504)
'
' INPUTS
'   X
'     Failures, an integer held in a Double
'
'   R
'     Successes, an integer held in a Double
'
'   ProbSuccess
'     Probability of success on a trial
'
'   Mass
'     Receives the mass
'
' RETURNS
'   TRUE with Mass set. FALSE, with Mass not to be used, when the pair route
'   does not apply; the caller then takes the logarithm in one Double
'
' BEHAVIOR
'   - Returns FALSE unless X > 0
'   - Takes the logarithm of dbinom(R; R + X, p) as a pair
'   - Adds Log(R / (R + X)) as a pair
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryBinomialLogPair, PROB_TryLogRatioPair, PROB_TryExpPair,
'   PROB_BP_Add
'
' NOTES
'   benchmark/negative_binomial_pair_study holds the model, the registration
'   and the measurements
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Trials              As Double          'R + X
    Dim BinH                As Double          'Log dbinom(R; R + X, p), high part
    Dim BinL                As Double          'Log dbinom(R; R + X, p), low part
    Dim RatioH              As Double          'Log(R / (R + X)), high part
    Dim RatioL              As Double          'Log(R / (R + X)), low part
    Dim LogH                As Double          'Logarithm of the mass, high part
    Dim LogL                As Double          'Logarithm of the mass, low part

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the zero count to the caller
        If Not (X > 0#) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE MASS
'------------------------------------------------------------------------------
    'Form the number of trials, exact for integers
        Trials = R + X
    'Take the Binomial logarithm as a pair
        If Not PROB_TryBinomialLogPair(R, Trials, ProbSuccess, 0#, BinH, BinL) Then
            Exit Function
        End If
    'Take the logarithm of R / (R + X) as a pair
        If Not PROB_TryLogRatioPair(R, Trials, 0#, RatioH, RatioL) Then Exit Function
    'Add the two
        PROB_BP_Add BinH, BinL, RatioH, RatioL, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryNegativeBinomialMassPair = PROB_TryExpPair(LogH, LogL, Mass)

End Function

Public Function PROB_TryGeometricMassPair( _
    ByVal K As Double, _
    ByVal ProbSuccess As Double, _
    ByRef Mass As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'               COMPUTE THE GEOMETRIC MASS FROM A PAIR LOGARITHM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Geometric mass p * (1 - p) ^ K for K > 0 and 0 < p < 1, with
'   K * Log(1 - p) carried as a pair of Doubles to the exponential
'
' WHY THIS EXISTS
'   The product K * Log(1 - p) is as large as the logarithm of the mass, and
'   in one Double its rounding is carried whole into the mass; far in the
'   tail Excel is closer (#504)
'
' INPUTS
'   K
'     Failures before the first success, an integer held in a Double
'
'   ProbSuccess
'     Probability of success on a trial
'
'   Mass
'     Receives the mass
'
' RETURNS
'   TRUE with Mass set. FALSE, with Mass not to be used, when the pair route
'   does not apply; the caller then takes the logarithm in one Double
'
' BEHAVIOR
'   - Returns FALSE unless K > 0 and 0 < p < 1
'   - Forms 1 - p exactly as a pair, and its logarithm as a pair
'   - Multiplies by K in pairs and adds Log(p)
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryLogRatioPair, PROB_TryExpPair, PROB_BP_Sum, PROB_BP_Mul,
'   PROB_BP_Add
'
' NOTES
'   benchmark/negative_binomial_pair_study holds the model, the registration
'   and the measurements
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim QH                  As Double          '1 - p, high part
    Dim QL                  As Double          '1 - p, low part
    Dim InvH                As Double          'Log(1 / (1 - p)), high part
    Dim InvL                As Double          'Log(1 / (1 - p)), low part
    Dim LogH                As Double          'Logarithm of the mass, high part
    Dim LogL                As Double          'Logarithm of the mass, low part

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the zero count and the certain outcomes to the caller
        If Not (K > 0#) Then Exit Function
        If Not (ProbSuccess > 0# And ProbSuccess < 1#) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE MASS
'------------------------------------------------------------------------------
    'Form 1 - p exactly
        PROB_BP_Sum 1#, -ProbSuccess, QH, QL
    'Take the logarithm of 1 / (1 - p) as a pair
        If Not PROB_TryLogRatioPair(1#, QH, QL, InvH, InvL) Then Exit Function
    'Multiply by the count; the sign makes it K * Log(1 - p)
        PROB_BP_Mul K, 0#, -InvH, -InvL, LogH, LogL
    'Add the logarithm of p
        PROB_BP_Add LogH, LogL, Log(ProbSuccess), 0#, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryGeometricMassPair = PROB_TryExpPair(LogH, LogL, Mass)

End Function

Public Function PROB_TryGammaDensityPair( _
    ByVal X As Double, _
    ByVal Shape As Double, _
    ByVal ScaleParam As Double, _
    ByVal LogRatio As Double, _
    ByVal LogScale As Double, _
    ByRef Density As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                COMPUTE THE GAMMA DENSITY FROM A PAIR DEVIANCE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Gamma density at a positive X, with the deviance and the
'   standardized argument X / ScaleParam carried as pairs of Doubles
'
' WHY THIS EXISTS
'   The logarithm of the density in one Double loses accuracy far from the
'   mean, where Excel is closer (#498). The chi-square density is this one
'   at Shape = df / 2 and ScaleParam = 2
'
' INPUTS
'   X
'     Argument, positive
'
'   Shape
'     Shape parameter, positive
'
'   ScaleParam
'     Scale parameter, positive
'
'   LogRatio
'     Log(X / ScaleParam), as the caller forms it
'
'   LogScale
'     Log(ScaleParam), as the caller forms it
'
'   Density
'     Receives the density
'
' RETURNS
'   TRUE with Density set. FALSE, with Density not to be used, when the pair
'   route does not apply; the caller then takes PROB_TryGammaLogPdf
'
' BEHAVIOR
'   - Forms X / ScaleParam as a pair
'   - Forms bd0(Shape, X / ScaleParam) as a pair
'   - Adds Log(Shape) / 2, LogRatio, PROB_HALF_LOG_TWO_PI, the Stirling error
'     and LogScale, the Doubles PROB_TryGammaLogPdf uses, to the pair
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryDeviancePair, PROB_TryExpPair, PROB_BP_Add, PROB_BP_Div,
'   PROB_StirlingError
'
' NOTES
'   The caller keeps X = 0, the validation and the positive-ratio subnormal
'   branch
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim StandardH           As Double          'X / ScaleParam, high part
    Dim StandardL           As Double          'X / ScaleParam, low part
    Dim DevH                As Double          'bd0(Shape, X / ScaleParam), high part
    Dim DevL                As Double          'bd0(Shape, X / ScaleParam), low part
    Dim LogH                As Double          'Logarithm of the density, high part
    Dim LogL                As Double          'Logarithm of the density, low part
    Dim HalfLog             As Double          'Log(Shape) / 2

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the edges and the extreme magnitudes to the caller
        If Not (X > 0# And Shape > 0# And ScaleParam > 0#) Then Exit Function
        If X < PROB_BD0_RATIO_MIN Or X > PROB_BD0_RATIO_MAX Then Exit Function
        If ScaleParam < PROB_BD0_RATIO_MIN Or ScaleParam > PROB_BD0_RATIO_MAX Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE DENSITY
'------------------------------------------------------------------------------
    'Form the standardized argument and the deviance as pairs
        PROB_BP_Div X, 0#, ScaleParam, 0#, StandardH, StandardL
        If Not PROB_TryDeviancePair(Shape, StandardH, StandardL, DevH, DevL) Then Exit Function
    'Add the other terms of the logarithm to the pair
        HalfLog = 0.5 * Log(Shape)
        PROB_BP_Add -DevH, -DevL, HalfLog, 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -LogRatio, 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_HALF_LOG_TWO_PI, 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_StirlingError(Shape), 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -LogScale, 0#, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryGammaDensityPair = PROB_TryExpPair(LogH, LogL, Density)

End Function

Private Function PROB_TryBetaCorePair( _
    ByVal XH As Double, _
    ByVal XL As Double, _
    ByVal YH As Double, _
    ByVal YL As Double, _
    ByVal Alpha As Double, _
    ByVal BetaShape As Double, _
    ByRef CoreH As Double, _
    ByRef CoreL As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'              FORM THE LOADER LOG-DENSITY OF THE BETA AS A PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns, as a pair of Doubles, the Loader logarithm of the Beta density
'   at X without its two terms -Log(X) and -Log(Y): the two deviances, the
'   half-logarithms, the constant and the three Stirling errors
'
' WHY THIS EXISTS
'   PROB_TryBetaLogPdf holds the two deviances in one Double each, and
'   forms Alpha + BetaShape, N * X and N * Y in Doubles before the deviances
'   see them. Far from the mean that is where the Beta and F densities lose
'   accuracy to Excel (#501). The Beta density adds -Log(X) and -Log(Y) to
'   this pair; in the F density those two terms cancel
'
' INPUTS
'   XH
'     High part of X
'
'   XL
'     Low part of X
'
'   YH
'     High part of Y = 1 - X
'
'   YL
'     Low part of Y
'
'   Alpha
'     First shape, positive
'
'   BetaShape
'     Second shape, positive
'
'   CoreH
'     Receives the high part
'
'   CoreL
'     Receives the low part
'
' RETURNS
'   TRUE with the pair set. FALSE, with the pair not to be used, when a
'   deviance cannot be formed as a pair; the caller then takes
'   PROB_TryBetaLogPdf
'
' BEHAVIOR
'   - Forms N = Alpha + BetaShape exactly, and N * X and N * Y as pairs
'   - Forms bd0(Alpha, N * X) and bd0(BetaShape, N * Y) as pairs
'   - Adds the half-logarithms, PROB_HALF_LOG_TWO_PI and the three Stirling
'     errors, the Doubles PROB_TryBetaLogPdf uses, to the pair
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryDeviancePair, PROB_BP_Sum, PROB_BP_Add, PROB_BP_Mul,
'   PROB_StirlingError
'
' NOTES
'   benchmark/density_pair_study holds the model, the registration and the
'   measurements
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NH                  As Double          'Alpha + BetaShape, high part
    Dim NL                  As Double          'Alpha + BetaShape, low part
    Dim MXH                 As Double          'N * X, high part
    Dim MXL                 As Double          'N * X, low part
    Dim MYH                 As Double          'N * Y, high part
    Dim MYL                 As Double          'N * Y, low part
    Dim DevAH               As Double          'bd0(Alpha, N * X), high part
    Dim DevAL               As Double          'bd0(Alpha, N * X), low part
    Dim DevBH               As Double          'bd0(BetaShape, N * Y), high part
    Dim DevBL               As Double          'bd0(BetaShape, N * Y), low part
    Dim HalfLogs            As Double          '(Log(Alpha) + Log(BetaShape) - Log(N)) / 2

'------------------------------------------------------------------------------
' FORM THE MEANS AND THE DEVIANCES
'------------------------------------------------------------------------------
    'Form N exactly and the two means as pairs
        PROB_BP_Sum Alpha, BetaShape, NH, NL
        PROB_BP_Mul NH, NL, XH, XL, MXH, MXL
        PROB_BP_Mul NH, NL, YH, YL, MYH, MYL
    'Form the two deviances as pairs
        If Not PROB_TryDeviancePair(Alpha, MXH, MXL, DevAH, DevAL) Then Exit Function
        If Not PROB_TryDeviancePair(BetaShape, MYH, MYL, DevBH, DevBL) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add the other terms of the logarithm to the pair
        HalfLogs = 0.5 * (Log(Alpha) + Log(BetaShape) - Log(NH))
        PROB_BP_Add -DevAH, -DevAL, -DevBH, -DevBL, CoreH, CoreL
        PROB_BP_Add CoreH, CoreL, HalfLogs, 0#, CoreH, CoreL
        PROB_BP_Add CoreH, CoreL, -PROB_HALF_LOG_TWO_PI, 0#, CoreH, CoreL
        PROB_BP_Add CoreH, CoreL, -PROB_StirlingError(Alpha), 0#, CoreH, CoreL
        PROB_BP_Add CoreH, CoreL, -PROB_StirlingError(BetaShape), 0#, CoreH, CoreL
        PROB_BP_Add CoreH, CoreL, PROB_StirlingError(NH), 0#, CoreH, CoreL
        PROB_TryBetaCorePair = True

End Function

Public Function PROB_TryBetaDensityPair( _
    ByVal X As Double, _
    ByVal Alpha As Double, _
    ByVal BetaShape As Double, _
    ByVal LogX As Double, _
    ByVal LogY As Double, _
    ByRef Density As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                 COMPUTE THE BETA DENSITY FROM PAIR DEVIANCES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Beta density at X strictly between 0 and 1, with the
'   deviances and their means carried as pairs of Doubles to the exponential
'
' WHY THIS EXISTS
'   The logarithm of the density in one Double loses accuracy far from the
'   mean, where Excel is closer (#501)
'
' INPUTS
'   X
'     Argument, strictly between 0 and 1
'
'   Alpha
'     First shape, positive
'
'   BetaShape
'     Second shape, positive
'
'   LogX
'     Log(X), as the caller forms it
'
'   LogY
'     Log(1 - X), as the caller forms it
'
'   Density
'     Receives the density
'
' RETURNS
'   TRUE with Density set. FALSE, with Density not to be used, when the pair
'   route does not apply; the caller then takes PROB_TryBetaLogPdf
'
' BEHAVIOR
'   - Forms 1 - X exactly, as a pair
'   - Takes the Loader logarithm without its two logarithms from
'     PROB_TryBetaCorePair, and adds -LogX and -LogY
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing; a failure is the FALSE return
'
' DEPENDENCIES
'   PROB_TryBetaCorePair, PROB_TryExpPair, PROB_BP_Sum, PROB_BP_Add
'
' NOTES
'   The caller keeps the validation, the shape envelope and the two
'   endpoints
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim YH                  As Double          '1 - X, high part
    Dim YL                  As Double          '1 - X, low part
    Dim LogH                As Double          'Logarithm of the density, high part
    Dim LogL                As Double          'Logarithm of the density, low part

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the endpoints and the outside of the support to the caller
        If Not (X > 0# And X < 1#) Then Exit Function
        If Not (Alpha > 0# And BetaShape > 0#) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE DENSITY
'------------------------------------------------------------------------------
    'Form 1 - X exactly and take the Loader logarithm as a pair
        PROB_BP_Sum 1#, -X, YH, YL
        If Not PROB_TryBetaCorePair(X, 0#, YH, YL, Alpha, BetaShape, LogH, LogL) Then
            Exit Function
        End If
    'Add the two logarithms the Beta density keeps
        PROB_BP_Add LogH, LogL, -LogX, 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -LogY, 0#, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryBetaDensityPair = PROB_TryExpPair(LogH, LogL, Density)

End Function

Public Function PROB_TryFDensityPair( _
    ByVal X As Double, _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    ByRef Density As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                  COMPUTE THE F DENSITY FROM PAIR DEVIANCES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the F density at a positive X, with the Beta arguments, the
'   deviances and their means carried as pairs of Doubles to the exponential
'
' WHY THIS EXISTS
'   The F density is a Beta density at U = r / (1 + r), r = X * d1 / d2.
'   Formed through an exponential and rounded, U and V = 1 / (1 + r) move
'   the deviances far from the mean, where Excel is closer (#501)
'
' INPUTS
'   X
'     Argument, positive
'
'   DegreesFreedom1
'     Numerator degrees of freedom, positive
'
'   DegreesFreedom2
'     Denominator degrees of freedom, positive
'
'   Density
'     Receives the density
'
' RETURNS
'   TRUE with Density set. FALSE, with Density not to be used, when the pair
'   route does not apply; the caller then takes its logarithmic form
'
' BEHAVIOR
'   - Returns FALSE with an argument, or the ratio r, outside
'     PROB_BD0_RATIO_MIN to PROB_BD0_RATIO_MAX
'   - Forms r, U and V as pairs
'   - Takes the Loader logarithm of the Beta density at shapes d1 / 2 and
'     d2 / 2 without its two logarithms, which cancel against those the F
'     density adds, and adds -Log(X)
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing: the range is checked before any pair operation
'
' DEPENDENCIES
'   PROB_TryBetaCorePair, PROB_TryExpPair, PROB_BP_Add, PROB_BP_Mul,
'   PROB_BP_Div, PROB_IsFinite
'
' NOTES
'   The caller keeps the validation, the shape envelope and X = 0
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Ratio               As Double          'r = X * d1 / d2, as a Double, for the range check
    Dim RH                  As Double          'r, high part
    Dim RL                  As Double          'r, low part
    Dim OnePlusH            As Double          '1 + r, high part
    Dim OnePlusL            As Double          '1 + r, low part
    Dim UH                  As Double          'U = r / (1 + r), high part
    Dim UL                  As Double          'U, low part
    Dim VH                  As Double          'V = 1 / (1 + r), high part
    Dim VL                  As Double          'V, low part
    Dim LogH                As Double          'Logarithm of the density, high part
    Dim LogL                As Double          'Logarithm of the density, low part

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the edges and the extreme magnitudes to the caller
        If Not PROB_IsFinite(X) Then Exit Function
        If X < PROB_BD0_RATIO_MIN Or X > PROB_BD0_RATIO_MAX Then Exit Function
        If DegreesFreedom1 < PROB_BD0_RATIO_MIN Or DegreesFreedom1 > PROB_BD0_RATIO_MAX Then
            Exit Function
        End If
        If DegreesFreedom2 < PROB_BD0_RATIO_MIN Or DegreesFreedom2 > PROB_BD0_RATIO_MAX Then
            Exit Function
        End If
    'Leave an extreme ratio to the caller: the three magnitudes cannot overflow it
        Ratio = X / DegreesFreedom2
        Ratio = Ratio * DegreesFreedom1
        If Ratio < PROB_BD0_RATIO_MIN Or Ratio > PROB_BD0_RATIO_MAX Then Exit Function

'------------------------------------------------------------------------------
' FORM THE BETA ARGUMENTS
'------------------------------------------------------------------------------
    'Form r = X * d1 / d2 as a pair
        PROB_BP_Mul X, 0#, DegreesFreedom1, 0#, RH, RL
        PROB_BP_Div RH, RL, DegreesFreedom2, 0#, RH, RL
    'Form U = r / (1 + r) and V = 1 / (1 + r) as pairs
        PROB_BP_Add 1#, 0#, RH, RL, OnePlusH, OnePlusL
        PROB_BP_Div RH, RL, OnePlusH, OnePlusL, UH, UL
        PROB_BP_Div 1#, 0#, OnePlusH, OnePlusL, VH, VL

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE DENSITY
'------------------------------------------------------------------------------
    'Take the Loader logarithm of the Beta density as a pair
        If Not PROB_TryBetaCorePair(UH, UL, VH, VL, 0.5 * DegreesFreedom1, _
            0.5 * DegreesFreedom2, LogH, LogL) Then
            Exit Function
        End If
    'Add the one logarithm the F density keeps
        PROB_BP_Add LogH, LogL, -Log(X), 0#, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryFDensityPair = PROB_TryExpPair(LogH, LogL, Density)

End Function

Public Function PROB_TryStudentTDensityPair( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Density As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                COMPUTE THE STUDENT T DENSITY IN LOADER'S FORM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Student t density at X in Loader's form, with its deviance
'   and its logarithm carried as pairs of Doubles to the exponential
'
' WHY THIS EXISTS
'   The logarithmic form multiplies Log(1 + X^2 / df) by (df + 1) / 2 and
'   rounds the product at its own size, and takes its constant from a
'   difference of log-gammas. Both lose accuracy to Excel (#501). Loader's
'   form has no log-gamma:
'
'     Exp(-bd0(df / 2, (df + 1) / 2) + d((df + 1) / 2) - d(df / 2)
'         + (df + 1) / 2 * Log(df / (df + X^2))) / Sqr(2 * Pi)
'
'   with d the Stirling error
'
' INPUTS
'   X
'     Evaluation point
'
'   DegreesFreedom
'     Degrees of freedom, positive
'
'   Density
'     Receives the density
'
' RETURNS
'   TRUE with Density set. FALSE, with Density not to be used, when the pair
'   route does not apply; the caller then takes PROB_TryStudentTPDF
'
' BEHAVIOR
'   - Returns FALSE with X beyond PROB_BD0_RATIO_MAX in size, or with df or
'     df + X^2 outside PROB_BD0_RATIO_MIN to PROB_BD0_RATIO_MAX
'   - Forms df + X^2 as a pair, and Log(df / (df + X^2)) as a pair
'   - Forms bd0(df / 2, (df + 1) / 2) as a pair
'   - Adds the two Stirling errors and PROB_HALF_LOG_TWO_PI to the pair
'   - Returns Exp(high) * (1 + low)
'
' ERROR POLICY
'   Raises nothing: X is bounded before it is squared
'
' DEPENDENCIES
'   PROB_TryLogRatioPair, PROB_TryDeviancePair, PROB_TryExpPair,
'   PROB_BP_Add, PROB_BP_Mul, PROB_StirlingError, PROB_IsFinite
'
' NOTES
'   PROB_TryStudentTPDF is not changed: the Student t inverse and the
'   central mass call it too
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HalfDF              As Double          'df / 2
    Dim HalfDFPlus          As Double          '(df + 1) / 2
    Dim SquareH             As Double          'X squared, high part
    Dim SquareL             As Double          'X squared, low part
    Dim TotalH              As Double          'df + X squared, high part
    Dim TotalL              As Double          'df + X squared, low part
    Dim LogH                As Double          'Logarithm of the density, high part
    Dim LogL                As Double          'Logarithm of the density, low part
    Dim DevH                As Double          'bd0(df / 2, (df + 1) / 2), high part
    Dim DevL                As Double          'bd0(df / 2, (df + 1) / 2), low part

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the extreme magnitudes to the caller, before X is squared
        If Not PROB_IsFinite(X) Then Exit Function
        If Abs(X) > PROB_BD0_RATIO_MAX Then Exit Function
        If Not (DegreesFreedom > 0#) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM OF THE DENSITY
'------------------------------------------------------------------------------
    'Form df + X^2 as a pair
        PROB_BP_Mul X, 0#, X, 0#, SquareH, SquareL
        PROB_BP_Add SquareH, SquareL, DegreesFreedom, 0#, TotalH, TotalL
    'Form (df + 1) / 2 * Log(df / (df + X^2)) as a pair
        HalfDF = 0.5 * DegreesFreedom
        HalfDFPlus = 0.5 * (DegreesFreedom + 1#)
        If Not PROB_TryLogRatioPair(DegreesFreedom, TotalH, TotalL, LogH, LogL) Then
            Exit Function
        End If
        PROB_BP_Mul HalfDFPlus, 0#, LogH, LogL, LogH, LogL
    'Subtract the deviance of the two half degrees of freedom
        If Not PROB_TryDeviancePair(HalfDF, HalfDFPlus, 0#, DevH, DevL) Then Exit Function
        PROB_BP_Add LogH, LogL, -DevH, -DevL, LogH, LogL
    'Add the two Stirling errors and the constant
        PROB_BP_Add LogH, LogL, PROB_StirlingError(HalfDFPlus), 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_StirlingError(HalfDF), 0#, LogH, LogL
        PROB_BP_Add LogH, LogL, -PROB_HALF_LOG_TWO_PI, 0#, LogH, LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the pair
        PROB_TryStudentTDensityPair = PROB_TryExpPair(LogH, LogL, Density)

End Function

Public Function PROB_TryStudentTTailPair( _
    ByVal AbsX As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Tail As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                  COMPUTE THE STUDENT T FAR TAIL FROM PAIRS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Student t right-tail probability P(T > AbsX), with the two
'   beta arguments, the logarithm of the incomplete-beta prefactor and the
'   continued fraction carried as pairs of Doubles
'
' WHY THIS EXISTS
'   Far in the tail the logarithm of the prefactor is of the size of
'   AbsX squared over two. In one Double, at arguments rounded to one Double
'   each, its rounding reaches the result, where Excel is closer (#365)
'
' INPUTS
'   AbsX
'     Absolute evaluation point, positive
'
'   DegreesFreedom
'     Degrees of freedom, positive
'
'   Tail
'     Receives the right-tail probability
'
' RETURNS
'   TRUE with Tail set. FALSE, with Tail not to be used, when the pair route
'   does not apply; the caller then takes its route in one Double
'
' BEHAVIOR
'   - Returns FALSE with an argument, or the ratio r = AbsX^2 / df, outside
'     PROB_BD0_RATIO_MIN to PROB_BD0_RATIO_MAX
'   - Forms r, Y = r / (1 + r) and X = 1 / (1 + r) as pairs
'   - Returns FALSE unless X is below the mean of the Beta distribution,
'     where the continued fraction of the lower tail converges
'   - Takes the logarithm of X^A * Y^B / Beta(A, B), A = df / 2 and B = 1 / 2,
'     as a pair: the Loader logarithm of the Beta density without its two
'     logarithms
'   - Takes the continued fraction at the pair X
'   - Returns Exp(high) * (1 + low) * fraction / A / 2
'
' ERROR POLICY
'   Raises nothing: the range is checked before any pair operation, and the
'   pair procedures report through their return value
'
' DEPENDENCIES
'   PROB_TryBetaCorePair, PROB_TryBetaContinuedFractionPair, PROB_TryExpPair,
'   PROB_BP_Add, PROB_BP_Mul, PROB_BP_Div, PROB_IsFinite
'
' NOTES
'   The caller keeps the validation, the closed forms and the region where
'   this route is taken
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Ratio               As Double          'r = AbsX^2 / df, as a Double, for the range check
    Dim A                   As Double          'First beta shape, df / 2
    Dim RH                  As Double          'r, high part
    Dim RL                  As Double          'r, low part
    Dim OnePlusH            As Double          '1 + r, high part
    Dim OnePlusL            As Double          '1 + r, low part
    Dim XH                  As Double          'X = 1 / (1 + r), high part
    Dim XL                  As Double          'X, low part
    Dim YH                  As Double          'Y = r / (1 + r), high part
    Dim YL                  As Double          'Y, low part
    Dim LogH                As Double          'Logarithm of the prefactor, high part
    Dim LogL                As Double          'Logarithm of the prefactor, low part
    Dim Factor              As Double          'Prefactor X^A * Y^B / Beta(A, B)
    Dim Fraction            As Double          'Continued fraction at X

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the edges and the extreme magnitudes to the caller
        If Not PROB_IsFinite(AbsX) Then Exit Function
        If AbsX < PROB_BD0_RATIO_MIN Or AbsX > PROB_BD0_RATIO_MAX Then Exit Function
        If DegreesFreedom < PROB_BD0_RATIO_MIN Or DegreesFreedom > PROB_BD0_RATIO_MAX Then
            Exit Function
        End If
    'Leave an extreme ratio to the caller: the two magnitudes cannot overflow it
        Ratio = AbsX / DegreesFreedom
        Ratio = Ratio * AbsX
        If Ratio < PROB_BD0_RATIO_MIN Or Ratio > PROB_BD0_RATIO_MAX Then Exit Function

'------------------------------------------------------------------------------
' FORM THE BETA ARGUMENTS
'------------------------------------------------------------------------------
    'Form r = AbsX^2 / df as a pair
        PROB_BP_Mul AbsX, 0#, AbsX, 0#, RH, RL
        PROB_BP_Div RH, RL, DegreesFreedom, 0#, RH, RL
    'Form Y = r / (1 + r) and X = 1 / (1 + r) as pairs
        PROB_BP_Add 1#, 0#, RH, RL, OnePlusH, OnePlusL
        PROB_BP_Div RH, RL, OnePlusH, OnePlusL, YH, YL
        PROB_BP_Div 1#, 0#, OnePlusH, OnePlusL, XH, XL
    'Leave the argument at or above the mean to the caller
        A = 0.5 * DegreesFreedom
        If Not XH < (A + 1#) / (A + 2.5) Then Exit Function

'------------------------------------------------------------------------------
' FORM THE PREFACTOR AND THE FRACTION
'------------------------------------------------------------------------------
    'Take the logarithm of the prefactor as a pair
        If Not PROB_TryBetaCorePair(XH, XL, YH, YL, A, 0.5, LogH, LogL) Then
            Exit Function
        End If
    'Take the continued fraction at the pair argument
        If Not PROB_TryBetaContinuedFractionPair(A, 0.5, XH, XL, Fraction) Then
            Exit Function
        End If
    'Exponentiate the pair
        If Not PROB_TryExpPair(LogH, LogL, Factor) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Halve the lower incomplete beta at X
        Tail = 0.5 * (Factor * Fraction / A)
        PROB_TryStudentTTailPair = True

End Function

Private Function PROB_TryBetaContinuedFractionPair( _
    ByVal A As Double, _
    ByVal B As Double, _
    ByVal XH As Double, _
    ByVal XL As Double, _
    ByRef Result As Double, _
    Optional ByRef ResultLow As Double, _
    Optional ByVal StopExponent As Long = 100) _
    As Boolean
'
'------------------------------------------------------------------------------
'                 INCOMPLETE BETA CONTINUED FRACTION IN PAIRS
'------------------------------------------------------------------------------
' PURPOSE
'   The modified-Lentz continued fraction of the incomplete beta function,
'   with every quantity carried as a pair of Doubles and the argument given
'   as a pair (#35)
'
' WHY THIS EXISTS
'   The beta inverse calls it with 1 - U as an exact pair, which the binary64
'   fraction receives rounded
'
' INPUTS
'   A
'     First shape of the fraction
'
'   B
'     Second shape of the fraction
'
'   XH
'     Argument, high part
'
'   XL
'     Argument, low part
'
'   Result
'     Receives the value, rounded to a Double
'
'   ResultLow
'     Optional. Receives the remainder of the value, so that Result and
'     ResultLow are its pair (#518)
'
'   StopExponent
'     Optional. The fraction stops when its increment is within
'     2^-StopExponent of one; 100 by default (#518)
'
' RETURNS
'   Boolean
'     TRUE  => Result holds the value, rounded to a Double, and ResultLow
'              the remainder
'     FALSE => a quantity left the studied range (1E100) or the fraction did
'              not settle in PROB_BETA_MAX_ITER steps. The caller then uses
'              the binary64 fraction; this is not an error
'
' BEHAVIOR
'   - The recurrences of PROB_TryBetaContinuedFraction in pair arithmetic
'   - Stops when the increment is within 2^-StopExponent of one, 2^-100
'     unless the caller asks otherwise
'
' ERROR POLICY
'   Nothing is raised: a run-time error inside the pair arithmetic declines
'   (FALSE)
'
' DEPENDENCIES
'   - PROB_BP_Add, PROB_BP_Mul, PROB_BP_Div, PROB_BP_InRange, PROB_B64_Pow2
'
' NOTES
'   Selected by the fix-comparison study of
'   benchmark/f_inverse_large_df_study (candidate P4)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim QabH                As Double          'A + B, high part
    Dim QabL                As Double          'A + B, low part
    Dim QapH                As Double          'A + 1, high part
    Dim QapL                As Double          'A + 1, low part
    Dim QamH                As Double          'A - 1, high part
    Dim QamL                As Double          'A - 1, low part
    Dim CH                  As Double          'Lentz c, high part
    Dim CL                  As Double          'Lentz c, low part
    Dim DH                  As Double          'Lentz d, high part
    Dim DL                  As Double          'Lentz d, low part
    Dim HH                  As Double          'Continued-fraction value, high part
    Dim HL                  As Double          'Continued-fraction value, low part
    Dim AaH                 As Double          'Coefficient, high part
    Dim AaL                 As Double          'Coefficient, low part
    Dim NH                  As Double          'Numerator, high part
    Dim NL                  As Double          'Numerator, low part
    Dim UH                  As Double          'Working factor, high part
    Dim UL                  As Double          'Working factor, low part
    Dim VH                  As Double          'Working factor, high part
    Dim VL                  As Double          'Working factor, low part
    Dim TH                  As Double          'Working value, high part
    Dim TL                  As Double          'Working value, low part
    Dim DelH                As Double          'Increment, high part
    Dim DelL                As Double          'Increment, low part
    Dim StopAt              As Double          '2^-StopExponent
    Dim Pass                As Long            'Even step, then odd step
    Dim M                   As Long            'Iteration index
    Dim M2                  As Double          '2 * M
    Dim MD                  As Double          'M as a Double

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Decline on any run-time error in the pair arithmetic
        On Error GoTo Declined
    'Form the stop and the shape sums as pairs
        StopAt = PROB_B64_Pow2(1023 - StopExponent)
        PROB_BP_Add A, 0#, B, 0#, QabH, QabL
        PROB_BP_Add A, 0#, 1#, 0#, QapH, QapL
        PROB_BP_Add A, 0#, -1#, 0#, QamH, QamL
        CH = 1#
        CL = 0#
    'D = 1 / (1 - Qab * X / Qap)
        PROB_BP_Mul QabH, QabL, XH, XL, TH, TL
        PROB_BP_Div TH, TL, QapH, QapL, TH, TL
        PROB_BP_Add 1#, 0#, -TH, -TL, TH, TL
        If Not PROB_BP_InRange(TH, TL) Then Exit Function
        If Abs(TH + TL) < PROB_FPMIN Then
            TH = PROB_FPMIN
            TL = 0#
        End If
        PROB_BP_Div 1#, 0#, TH, TL, DH, DL
        HH = DH
        HL = DL

'------------------------------------------------------------------------------
' ITERATE
'------------------------------------------------------------------------------
    'Run the even and the odd step of each iteration
        For M = 1 To PROB_BETA_MAX_ITER
            MD = CDbl(M)
            M2 = 2# * MD
            For Pass = 1 To 2
                If Pass = 1 Then
                    'Aa = M * (B - M) * X / ((Qam + 2M) * (A + 2M))
                    PROB_BP_Add B, 0#, -MD, 0#, UH, UL
                    PROB_BP_Mul MD, 0#, UH, UL, NH, NL
                    PROB_BP_Mul NH, NL, XH, XL, NH, NL
                    PROB_BP_Add QamH, QamL, M2, 0#, UH, UL
                    PROB_BP_Add A, 0#, M2, 0#, VH, VL
                Else
                    'Aa = -(A + M) * (Qab + M) * X / ((A + 2M) * (Qap + 2M))
                    PROB_BP_Add A, 0#, MD, 0#, UH, UL
                    PROB_BP_Add QabH, QabL, MD, 0#, VH, VL
                    UH = -UH
                    UL = -UL
                    PROB_BP_Mul UH, UL, VH, VL, NH, NL
                    PROB_BP_Mul NH, NL, XH, XL, NH, NL
                    PROB_BP_Add A, 0#, M2, 0#, UH, UL
                    PROB_BP_Add QapH, QapL, M2, 0#, VH, VL
                End If
                PROB_BP_Mul UH, UL, VH, VL, TH, TL
                PROB_BP_Div NH, NL, TH, TL, AaH, AaL

                'D = 1 / (1 + Aa * D)
                PROB_BP_Mul AaH, AaL, DH, DL, TH, TL
                PROB_BP_Add 1#, 0#, TH, TL, TH, TL
                If Not PROB_BP_InRange(TH, TL) Then Exit Function
                If Abs(TH + TL) < PROB_FPMIN Then
                    TH = PROB_FPMIN
                    TL = 0#
                End If
                PROB_BP_Div 1#, 0#, TH, TL, DH, DL

                'C = 1 + Aa / C
                PROB_BP_Div AaH, AaL, CH, CL, TH, TL
                PROB_BP_Add 1#, 0#, TH, TL, CH, CL
                If Not PROB_BP_InRange(CH, CL) Then Exit Function
                If Abs(CH + CL) < PROB_FPMIN Then
                    CH = PROB_FPMIN
                    CL = 0#
                End If

                If Pass = 1 Then
                    'H = H * D * C
                    PROB_BP_Mul HH, HL, DH, DL, HH, HL
                    PROB_BP_Mul HH, HL, CH, CL, HH, HL
                    If Not PROB_BP_InRange(HH, HL) Then Exit Function
                Else
                    'Del = D * C;  H = H * Del
                    PROB_BP_Mul DH, DL, CH, CL, DelH, DelL
                    If Not PROB_BP_InRange(DelH, DelL) Then Exit Function
                    PROB_BP_Mul HH, HL, DelH, DelL, HH, HL
                    If Not PROB_BP_InRange(HH, HL) Then Exit Function
                    PROB_BP_Add DelH, DelL, -1#, 0#, TH, TL
                    If Abs(TH + TL) <= StopAt Then
                        Result = HH + HL
                        ResultLow = HL - (Result - HH)
                        PROB_TryBetaContinuedFractionPair = True
                        Exit Function
                    End If
                End If
            Next Pass
        Next M

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Not settled: decline
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Declined:
    'Decline without raising
        Err.Clear

End Function

Private Function PROB_TryBetaTailsPair( _
    ByVal X As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef LowerTail As Double, _
    ByRef UpperTail As Double, _
    ByRef FailMsg As String, _
    Optional ByVal Binary64 As Boolean = False, _
    Optional ByVal Branch As Long = PROB_BETA_TAIL_BY_MEAN) _
    As Boolean
'
'------------------------------------------------------------------------------
'                      BOTH TAILS OF THE INCOMPLETE BETA
'------------------------------------------------------------------------------
' PURPOSE
'   Both tails of I_X(A, B) at a Double X, for the beta inverse (#35): the
'   lower tail I_X(A, B) and the upper tail 1 - I_X(A, B). The smaller of
'   the two is computed directly; the other is its complement
'
' WHY THIS EXISTS
'   The beta inverse solves for the tail that is small, and needs it without
'   the cancellation of one minus the other. From the mean the argument 1 - X
'   is carried as an exact pair of Doubles, which a single Double cannot hold
'
' INPUTS
'   X
'     Argument, a Double
'
'   A
'     First shape; A > 0
'
'   B
'     Second shape; B > 0
'
'   LowerTail
'     Receives I_X(A, B), in [0, 1]
'
'   UpperTail
'     Receives 1 - I_X(A, B), in [0, 1]
'
'   FailMsg
'     Receives the failure description when the function returns FALSE
'
'   Binary64
'     Optional. TRUE skips the pair fraction (#359)
'
'   Branch
'     Optional. PROB_BETA_TAIL_BY_MEAN (default) lets the mean choose the tail
'     computed directly; PROB_BETA_TAIL_LOWER or PROB_BETA_TAIL_UPPER forces it
'     (#518)
'
' RETURNS
'   Boolean
'     TRUE  => LowerTail and UpperTail are set, each in [0, 1]
'     FALSE => the factor overflowed or no fraction converged (FailMsg set)
'
' BEHAVIOR
'   - The factor is that of PROB_TryBetaRegularized, with Y = 1 - X, except
'     where A + B <= PROB_LG1P_SERIES_MAX (#518): there it is formed with the
'     log-gamma of 1 + A, 1 + B and 1 + A + B, since
'     1 / (A Beta(A, B)) = B / (A + B) * G(1 + A + B) / (G(1 + A) G(1 + B)),
'     not with LogBeta, whose three terms near Log(1 / shape) cancel
'   - Branch forces the tail computed directly; by default it is the lower
'     tail below the mean and the upper tail from it
'   - Below the mean the continued fraction gives the lower tail. From the
'     mean it gives the upper tail, at the argument 1 - X carried as an exact
'     pair of Doubles
'   - The pair fraction PROB_TryBetaContinuedFractionPair answers. Where it
'     declines, the binary64 fraction answers as before #35
'   - With Binary64 the pair fraction is not tried: the binary64 fraction
'     answers, stopped at PROB_BETAINV_FAST_EPS, at the rounded argument
'     (#359). From the mean that argument, 1 - X, is no longer exact
'
' ERROR POLICY
'   Predictable numerical failure is reported through FALSE and FailMsg.
'   Nothing is raised
'
' DEPENDENCIES
'   - PROB_IBetaUsesLoader, PROB_TryBetaLogPdf, PROB_LogBeta, PROB_TryExp,
'     PROB_TryLogGamma1p
'   - PROB_TryBetaContinuedFractionPair, PROB_TryBetaContinuedFraction
'   - PROB_BP_Add
'
' NOTES
'   None
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Y                   As Double          '1 - X, rounded
    Dim YH                  As Double          '1 - X, high part
    Dim YL                  As Double          '1 - X, low part
    Dim LogBt               As Double          'Log of the common beta factor
    Dim Bt                  As Double          'Common beta factor
    Dim CFValue             As Double          'Continued-fraction value
    Dim Value               As Double          'The tail computed directly
    Dim SmallShapes         As Boolean         'A + B <= PROB_LG1P_SERIES_MAX (#518)
    Dim LowerBranch         As Boolean         'TRUE when the lower tail is computed directly
    Dim LogGammaSum         As Double          'Log Gamma(1 + A + B)
    Dim LogGammaA           As Double          'Log Gamma(1 + A)
    Dim LogGammaB           As Double          'Log Gamma(1 + B)

'------------------------------------------------------------------------------
' HANDLE BOUNDARIES
'------------------------------------------------------------------------------
    'Return both tails exactly at or below zero
        If X <= 0# Then
            LowerTail = 0#
            UpperTail = 1#
            PROB_TryBetaTailsPair = True
            Exit Function
        End If
    'Form the rounded complement and return both tails exactly at or above one
        Y = 1# - X
        If Y <= 0# Then
            LowerTail = 1#
            UpperTail = 0#
            PROB_TryBetaTailsPair = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' COMPUTE COMMON FACTOR
'------------------------------------------------------------------------------
    'Form the log of X^A * Y^B / Beta(A, B) as PROB_TryBetaRegularized does,
    'or, at small shape sums, the log of X^A * Y^B * G(1 + A + B) /
    '(G(1 + A) G(1 + B)), every term of which is small (#518)
        SmallShapes = (A + B <= PROB_LG1P_SERIES_MAX)
        If SmallShapes Then
            If Not PROB_TryLogGamma1p(A + B, LogGammaSum, FailMsg) Then Exit Function
            If Not PROB_TryLogGamma1p(A, LogGammaA, FailMsg) Then Exit Function
            If Not PROB_TryLogGamma1p(B, LogGammaB, FailMsg) Then Exit Function
            LogBt = A * Log(X) + B * Log(Y) + LogGammaSum - LogGammaA - LogGammaB
        ElseIf PROB_IBetaUsesLoader(A, B) Then
            If Not PROB_TryBetaLogPdf(X, Y, A, B, Log(X), Log(Y), LogBt, FailMsg) Then
                Exit Function
            End If
            LogBt = LogBt + Log(X) + Log(Y)
        Else
            LogBt = A * Log(X) + B * Log(Y) - PROB_LogBeta(A, B)
        End If
    'Exponentiate; underflow to zero is a valid result at the far edges
        If Not PROB_TryExp(LogBt, Bt) Then
            FailMsg = "Incomplete beta factor overflowed for A = " & A & _
                ", B = " & B
            Exit Function
        End If

'------------------------------------------------------------------------------
' EVALUATE CONTINUED FRACTION
'------------------------------------------------------------------------------
    'Choose the tail computed directly: the one Branch names, or by the mean
        If Branch = PROB_BETA_TAIL_LOWER Then
            LowerBranch = True
        ElseIf Branch = PROB_BETA_TAIL_UPPER Then
            LowerBranch = False
        Else
            LowerBranch = (X < (A + 1#) / (A + B + 2#))
        End If
    'The lower branch's fraction gives the lower tail; the upper branch's gives
    'the upper tail, at 1 - X carried as an exact pair unless Binary64 is set
        If LowerBranch Then
            If Binary64 Then
                If Not PROB_TryBetaContinuedFraction( _
                    A, B, X, CFValue, FailMsg, PROB_BETAINV_FAST_EPS) Then Exit Function
            ElseIf Not PROB_TryBetaContinuedFractionPair(A, B, X, 0#, CFValue) Then
                If Not PROB_TryBetaContinuedFraction(A, B, X, CFValue, FailMsg) Then Exit Function
            End If
            If SmallShapes Then
                Value = Bt * (B / (A + B)) * CFValue
            Else
                Value = Bt * CFValue / A
            End If
            If Value < 0# Then Value = 0#
            If Value > 1# Then Value = 1#
            LowerTail = Value
            UpperTail = 1# - Value
        Else
            If Binary64 Then
                If Not PROB_TryBetaContinuedFraction( _
                    B, A, Y, CFValue, FailMsg, PROB_BETAINV_FAST_EPS) Then Exit Function
            Else
                PROB_BP_Add 1#, 0#, -X, 0#, YH, YL
                If Not PROB_TryBetaContinuedFractionPair(B, A, YH, YL, CFValue) Then
                    If Not PROB_TryBetaContinuedFraction(B, A, Y, CFValue, FailMsg) Then Exit Function
                End If
            End If
            If SmallShapes Then
                Value = Bt * (A / (A + B)) * CFValue
            Else
                Value = Bt * CFValue / B
            End If
            If Value < 0# Then Value = 0#
            If Value > 1# Then Value = 1#
            UpperTail = Value
            LowerTail = 1# - Value
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report that both tails are set
        PROB_TryBetaTailsPair = True

End Function

Public Function PROB_TryBetaLowerNearOne( _
    ByVal Y As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Result As Double) _
    As Boolean
'
'==============================================================================
' PROB_TryBetaLowerNearOne
'------------------------------------------------------------------------------
' PURPOSE
'   I_(1 - Y)(A, B) for a small Y and a large A: the lower tail of the
'   incomplete beta function at an argument near one, given by its
'   complement (#213).
'
' WHY THIS EXISTS
'   PROB_TryBetaRegularized evaluates its continued fraction at X as a
'   Double. Near one, with A large, the fraction's leading denominator
'   1 - (A + B) X / (A + 1) is a difference of nearly equal numbers, and the
'   rounding of X is multiplied by about A / (1/2 + A Y): 8E-11 relative in
'   the Student-t tail at df = 1E7 just above |t| = 8. Here the fraction
'   receives X = 1 - Y as an exact pair of Doubles.
'
' BEHAVIOR
'   - Serves 0 < Y < 1/2, A + B at or above PROB_IBETA_LOADER_MIN_SHAPE, and
'     an argument below the mean (A + 1) / (A + B + 2), where the fraction
'     gives the lower tail directly.
'   - The prefactor is the Loader form of PROB_TryBetaRegularized, unchanged.
'   - The fraction is PROB_TryBetaContinuedFractionPair.
'
' RETURNS
'   Boolean
'     TRUE  => Result holds I_(1 - Y)(A, B), in [0, 1].
'     FALSE => the case is not served or a step declined. This is not an
'              error: the caller uses PROB_TryBetaRegularized.
'
' DEPENDENCIES
'   - PROB_TryBetaLogPdf, PROB_TryExp
'   - PROB_TryBetaContinuedFractionPair, PROB_BP_Add
'==============================================================================
'
    Dim X                   As Double          '1 - Y, rounded
    Dim XH                  As Double          '1 - Y, high part
    Dim XL                  As Double          '1 - Y, low part
    Dim LogX                As Double          'Log(X)
    Dim LogY                As Double          'Log(Y)
    Dim LogBt               As Double          'Log of the beta factor
    Dim Bt                  As Double          'Beta factor
    Dim CFValue             As Double          'Continued-fraction value
    Dim Value               As Double          'Result before the clamp
    Dim Msg                 As String          'Discarded failure text

    If Not (Y > 0# And Y < 0.5) Then Exit Function
    If A + B < PROB_IBETA_LOADER_MIN_SHAPE Then Exit Function

    X = 1# - Y
    If Not (X < (A + 1#) / (A + B + 2#)) Then Exit Function

    LogX = Log(X)
    LogY = Log(Y)
    If Not PROB_TryBetaLogPdf(X, Y, A, B, LogX, LogY, LogBt, Msg) Then Exit Function
    LogBt = LogBt + LogX + LogY
    If Not PROB_TryExp(LogBt, Bt) Then Exit Function
    If Bt <= 0# Then Exit Function

    PROB_BP_Add 1#, 0#, -Y, 0#, XH, XL
    If Not PROB_TryBetaContinuedFractionPair(A, B, XH, XL, CFValue) Then Exit Function

    Value = Bt * CFValue / A
    If Value < 0# Then Value = 0#
    If Value > 1# Then Value = 1#
    Result = Value
    PROB_TryBetaLowerNearOne = True
End Function

Private Function PROB_TryBetaInvResidual( _
    ByVal U As Double, _
    ByVal Sa As Double, _
    ByVal Sb As Double, _
    ByVal MatchLower As Boolean, _
    ByVal Target As Double, _
    ByRef Residual As Double, _
    ByRef FailMsg As String, _
    Optional ByVal Binary64 As Boolean = False) _
    As Boolean
'
'------------------------------------------------------------------------------
'                         RESIDUAL OF THE BETA INVERSE
'------------------------------------------------------------------------------
' PURPOSE
'   The residual the beta inverse drives to zero at U (#35), formed on the
'   smaller probability tail: the lower tail minus its target, or the upper
'   tail's target minus the upper tail. Both grow with U
'
' WHY THIS EXISTS
'   The ten residual evaluations of PROB_TryBetaInvRegularized share one rule
'   for the tail they match and how it is computed
'
' INPUTS
'   U
'     The iterate, in (0, 1)
'   Sa
'     First shape of the solved member
'   Sb
'     Second shape of the solved member
'   MatchLower
'     TRUE matches the lower tail, FALSE the upper one
'   Target
'     The probability of the matched tail
'   Residual
'     Receives the residual, which grows with U
'   FailMsg
'     Receives the failure description when the function returns FALSE
'   Binary64
'     Optional. TRUE selects the binary64 fraction of PROB_TryBetaTailsPair
'     (#359)
'
' RETURNS
'   Boolean
'     TRUE  => Residual is set
'     FALSE => PROB_TryBetaTailsPair failed (FailMsg set)
'
' BEHAVIOR
'   - Where Sa + Sb <= PROB_LG1P_SERIES_MAX and both U and 1 - U are at
'     least PROB_BETAINV_DIRECT_MIN the matched tail is computed directly,
'     not as the complement of the other one (#518); elsewhere the mean
'     chooses, as before
'   - Nearer an end the fraction of the far tail needs a number of steps
'     that grows without bound and at last does not settle, so the mean
'     chooses there too
'   - Forms the matched tail minus its target, or its target minus the upper
'     tail
'
' ERROR POLICY
'   Nothing is raised; a failure of the tails is reported through FALSE
'
' DEPENDENCIES
'   PROB_TryBetaTailsPair
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LowerTail           As Double          'I_U(Sa, Sb)
    Dim UpperTail           As Double          '1 - I_U(Sa, Sb)
    Dim Branch              As Long            'Tail computed directly

'------------------------------------------------------------------------------
' EVALUATE BOTH TAILS
'------------------------------------------------------------------------------
    'At small shape sums, away from both ends, compute the matched tail
    'directly (#518); elsewhere let the mean choose
        Branch = PROB_BETA_TAIL_BY_MEAN
        If Sa + Sb <= PROB_LG1P_SERIES_MAX Then
            If U >= PROB_BETAINV_DIRECT_MIN And 1# - U >= PROB_BETAINV_DIRECT_MIN Then
                If MatchLower Then
                    Branch = PROB_BETA_TAIL_LOWER
                Else
                    Branch = PROB_BETA_TAIL_UPPER
                End If
            End If
        End If
    'Evaluate both tails at U
        If Not PROB_TryBetaTailsPair( _
            U, Sa, Sb, LowerTail, UpperTail, FailMsg, Binary64, Branch) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Form the residual on the matched tail
        If MatchLower Then
            Residual = LowerTail - Target
        Else
            Residual = Target - UpperTail
        End If
        PROB_TryBetaInvResidual = True

End Function

Private Function PROB_TryBetaPairExp( _
    ByVal EH As Double, _
    ByVal EL As Double, _
    ByRef RH As Double, _
    ByRef RL As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                       EXPONENTIAL OF A PAIR OF DOUBLES
'------------------------------------------------------------------------------
' PURPOSE
'   Exp(EH + EL) as a pair of Doubles, for the pair residual of the beta
'   inverse (#518)
'
' WHY THIS EXISTS
'   The factor of the incomplete beta at small shape sums is the exponential
'   of a pair; the binary64 Exp rounds it to 2^-53, more than the polish of
'   the beta inverse can carry
'
' INPUTS
'   EH
'     Exponent, high part
'
'   EL
'     Exponent, low part
'
'   RH
'     Receives the value, high part
'
'   RL
'     Receives the value, low part
'
' RETURNS
'   Boolean
'     TRUE  => RH and RL are set
'     FALSE => EH is outside [-700, 700]
'
' BEHAVIOR
'   - K is the nearest integer to EH / log 2 and R = E - K log 2, as a pair
'   - Expm1(R / 256) by its Taylor polynomial of degree 9, then doubled back
'     eight times with Expm1(2S) = Expm1(S) (2 + Expm1(S))
'   - The result 1 + Expm1(R) is scaled by 2^K, exactly
'
' ERROR POLICY
'   Nothing is raised; an exponent out of range declines (FALSE)
'
' DEPENDENCIES
'   - PROB_BP_Add, PROB_BP_Mul, PROB_BP_Div, PROB_B64_Pow2
'   - PROB_DD_SP_FromWords
'
' NOTES
'   Modelled Double by Double in benchmark/beta_inverse_pair_polish/
'   pair_model.py (pair_exp)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Ln2H                As Double          'Log 2, high part
    Dim Ln2L                As Double          'Log 2, low part
    Dim K                   As Long            'Power of two
    Dim TH                  As Double          'Working value, high part
    Dim TL                  As Double          'Working value, low part
    Dim SH                  As Double          'R / 256, high part
    Dim SL                  As Double          'R / 256, low part
    Dim AH                  As Double          'Taylor accumulator, high part
    Dim AL                  As Double          'Taylor accumulator, low part
    Dim MH                  As Double          'Expm1, high part
    Dim ML                  As Double          'Expm1, low part
    Dim Scale2              As Double          '2^K
    Dim J                   As Long            'Term or doubling index

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Decline an exponent whose value or reduction leaves the normal range
        If Not (EH >= -700# And EH <= 700#) Then Exit Function

'------------------------------------------------------------------------------
' REDUCE THE ARGUMENT
'------------------------------------------------------------------------------
    'R = E - K log 2, with log 2 as an exact pair
        Ln2H = PROB_DD_SP_FromWords(&H3FE62E42&, &HFEFA39EF&)
        Ln2L = PROB_DD_SP_FromWords(&H3C7ABC9E&, &H3B39803F&)
        K = CLng(Int(EH / Ln2H + 0.5))
        PROB_BP_Mul Ln2H, Ln2L, CDbl(K), 0#, TH, TL
        PROB_BP_Add EH, EL, -TH, -TL, TH, TL
    'Divide by 256, exactly
        SH = TH / 256#
        SL = TL / 256#

'------------------------------------------------------------------------------
' EVALUATE THE POLYNOMIAL
'------------------------------------------------------------------------------
    'Horner: 1 + S / J (1 + ...), J = 9 .. 2, then times S
        AH = 1#
        AL = 0#
        For J = 9 To 2 Step -1
            PROB_BP_Mul AH, AL, SH, SL, AH, AL
            PROB_BP_Div AH, AL, CDbl(J), 0#, AH, AL
            PROB_BP_Add 1#, 0#, AH, AL, AH, AL
        Next J
        PROB_BP_Mul AH, AL, SH, SL, MH, ML
    'Double back: Expm1(2S) = Expm1(S) (2 + Expm1(S))
        For J = 1 To 8
            PROB_BP_Add MH, ML, 2#, 0#, TH, TL
            PROB_BP_Mul MH, ML, TH, TL, MH, ML
        Next J

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add one and scale by 2^K
        PROB_BP_Add 1#, 0#, MH, ML, TH, TL
        Scale2 = PROB_B64_Pow2(K + 1023)
        RH = TH * Scale2
        RL = TL * Scale2
        PROB_TryBetaPairExp = True

End Function

Private Sub PROB_BetaLogGammaRatioPair( _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef DH As Double, _
    ByRef DL As Double)
'
'------------------------------------------------------------------------------
'                 LOG-GAMMA RATIO OF THE BETA FACTOR AS A PAIR
'------------------------------------------------------------------------------
' PURPOSE
'   D = L(A + B) - L(A) - L(B), L(Z) = Log(Gamma(1 + Z)), as a pair of
'   Doubles, for A + B <= PROB_LG1P_SERIES_MAX (#518)
'
' WHY THIS EXISTS
'   The factor of the pair residual of the beta inverse needs D to about
'   2^-64 absolute. The first-order terms of the three series cancel
'   exactly, so D is summed as one series in which they never appear
'
' INPUTS
'   A
'     First shape; A > 0
'
'   B
'     Second shape; B > 0, A + B <= PROB_LG1P_SERIES_MAX
'
'   DH
'     Receives D, high part
'
'   DL
'     Receives D, low part
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - D = sum over K >= 2 of C_K P_K, C_K = (-1)^K Zeta(K) / K and
'     P_K = (A + B)^K - A^K - B^K
'   - The terms K = 2 and 3, Zeta(2) A B and -Zeta(3) A B (A + B), are pairs
'   - The terms K = 4 .. 30 are summed in binary64, with
'     P_(K+1) = (A + B) P_K + A B (A^(K-1) + B^(K-1)), which has no
'     cancellation
'
' ERROR POLICY
'   Nothing is raised; no validation is performed (precondition)
'
' DEPENDENCIES
'   - PROB_B64_TwoProd, PROB_BP_Sum, PROB_BP_Mul, PROB_BP_Add
'   - PROB_DD_SP_FromWords
'
' NOTES
'   Modelled Double by Double in benchmark/beta_inverse_pair_polish/
'   pair_model.py (log_gamma_ratio). The coefficients load on the first call
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Static Coef(4 To 30)    As Double          'C_K, K = 4 .. 30
    Static Ready            As Boolean         'TRUE once Coef is loaded
    Dim PH                  As Double          'A B, high part
    Dim PL                  As Double          'A B, low part
    Dim SH                  As Double          'A + B, high part
    Dim SL                  As Double          'A + B, low part
    Dim TH                  As Double          'Working value, high part
    Dim TL                  As Double          'Working value, low part
    Dim D2H                 As Double          'Term 2, high part
    Dim D2L                 As Double          'Term 2, low part
    Dim D3H                 As Double          'Zeta(3) A B (A + B), high part
    Dim D3L                 As Double          'Zeta(3) A B (A + B), low part
    Dim S                   As Double          'A + B, rounded
    Dim Ab                  As Double          'A B, rounded
    Dim Pk                  As Double          'P_K
    Dim Ak                  As Double          'A^(K-2)
    Dim Bk                  As Double          'B^(K-2)
    Dim Rest                As Double          'Sum of the terms K = 4 .. 30
    Dim K                   As Long            'Term index

'------------------------------------------------------------------------------
' LOAD COEFFICIENTS
'------------------------------------------------------------------------------
    'Load C_K, K = 4 .. 30, on the first call
        If Not Ready Then
            Coef(4) = PROB_DD_SP_FromWords(&H3FD15132&, &H2AC7D848&)
            Coef(5) = PROB_DD_SP_FromWords(&HBFCA8B9C&, &H17AA6149&)
            Coef(6) = PROB_DD_SP_FromWords(&H3FC5B40C&, &HB100C306&)
            Coef(7) = PROB_DD_SP_FromWords(&HBFC2703A&, &H1DCEA3AE&)
            Coef(8) = PROB_DD_SP_FromWords(&H3FC010B3&, &H6AF86397&)
            Coef(9) = PROB_DD_SP_FromWords(&HBFBC8067&, &H06D57DB4&)
            Coef(10) = PROB_DD_SP_FromWords(&H3FB9A01E&, &H385D5F8F&)
            Coef(11) = PROB_DD_SP_FromWords(&HBFB748C3&, &H3114C6D6&)
            Coef(12) = PROB_DD_SP_FromWords(&H3FB556AD&, &H63243BC4&)
            Coef(13) = PROB_DD_SP_FromWords(&HBFB3B1D9&, &H71FC5985&)
            Coef(14) = PROB_DD_SP_FromWords(&H3FB2496D&, &HF8320C5F&)
            Coef(15) = PROB_DD_SP_FromWords(&HBFB11133&, &H476E7FE0&)
            Coef(16) = PROB_DD_SP_FromWords(&H3FB00010&, &H064CDEB2&)
            Coef(17) = PROB_DD_SP_FromWords(&HBFAE1E2D&, &H311E8ABD&)
            Coef(18) = PROB_DD_SP_FromWords(&H3FAC71CE&, &H3A20B419&)
            Coef(19) = PROB_DD_SP_FromWords(&HBFAAF28A&, &H1B5688A0&)
            Coef(20) = PROB_DD_SP_FromWords(&H3FA9999B&, &H3352D5BA&)
            Coef(21) = PROB_DD_SP_FromWords(&HBFA86186&, &HDB77BFBF&)
            Coef(22) = PROB_DD_SP_FromWords(&H3FA745D1&, &HD1778DF9&)
            Coef(23) = PROB_DD_SP_FromWords(&HBFA642C8&, &H8591B66D&)
            Coef(24) = PROB_DD_SP_FromWords(&H3FA55555&, &H6AAAFDCD&)
            Coef(25) = PROB_DD_SP_FromWords(&HBFA47AE1&, &H51EB9FB7&)
            Coef(26) = PROB_DD_SP_FromWords(&H3FA3B13B&, &H189D925E&)
            Coef(27) = PROB_DD_SP_FromWords(&HBFA2F684&, &HC00002BC&)
            Coef(28) = PROB_DD_SP_FromWords(&H3FA24924&, &H936DB7BC&)
            Coef(29) = PROB_DD_SP_FromWords(&HBFA1A7B9&, &H61A7B9AA&)
            Coef(30) = PROB_DD_SP_FromWords(&H3FA11111&, &H1155556D&)
            Ready = True
        End If

'------------------------------------------------------------------------------
' COMPUTE THE PAIR TERMS
'------------------------------------------------------------------------------
    'Term 2: Zeta(2) A B
        PROB_B64_TwoProd A, B, PH, PL
        PROB_BP_Mul PROB_DD_SP_FromWords(&H3FFA51A6&, &H625307D3&), _
            PROB_DD_SP_FromWords(&H3C81873D&, &H8912200C&), PH, PL, D2H, D2L
    'Term 3: -Zeta(3) A B (A + B)
        PROB_BP_Sum A, B, SH, SL
        PROB_BP_Mul PH, PL, SH, SL, TH, TL
        PROB_BP_Mul PROB_DD_SP_FromWords(&H3FF33BA0&, &H04F00621&), _
            PROB_DD_SP_FromWords(&H3C8C1B8B&, &H8AE2CF35&), TH, TL, D3H, D3L
        PROB_BP_Add D2H, D2L, -D3H, -D3L, TH, TL

'------------------------------------------------------------------------------
' SUM THE BINARY64 TERMS
'------------------------------------------------------------------------------
    'P_3 = 3 A B (A + B); then P_K and C_K P_K for K = 4 .. 30
        S = A + B
        Ab = A * B
        Pk = 3# * Ab * S
        Ak = A
        Bk = B
        Rest = 0#
        For K = 4 To 30
            Ak = Ak * A
            Bk = Bk * B
            Pk = S * Pk + Ab * (Ak + Bk)
            Rest = Rest + Coef(K) * Pk
        Next K

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add the binary64 terms to the pair terms
        PROB_BP_Add TH, TL, Rest, 0#, DH, DL

End Sub

Private Function PROB_TryBetaInvPairResidual( _
    ByVal U As Double, _
    ByVal Sa As Double, _
    ByVal Sb As Double, _
    ByVal MatchLower As Boolean, _
    ByVal Target As Double, _
    ByRef Residual As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                    RESIDUAL OF THE BETA INVERSE IN PAIRS
'------------------------------------------------------------------------------
' PURPOSE
'   The residual of PROB_TryBetaInvResidual at small shape sums, with the
'   matched tail computed directly in pair arithmetic (#518, rule R3)
'
' WHY THIS EXISTS
'   In binary64 the matched tail carries a relative error of a few 2^-53,
'   enough to settle the beta inverse up to some units of p away from the
'   nearest Double; the polish needs the residual to about 2^-56
'
' INPUTS
'   U
'     The iterate; a normal Double below 1/2
'
'   Sa
'     First shape of the solved member
'
'   Sb
'     Second shape; Sa + Sb <= PROB_LG1P_SERIES_MAX
'
'   MatchLower
'     TRUE matches the lower tail, FALSE the upper one
'
'   Target
'     The probability of the matched tail
'
'   Residual
'     Receives the residual, rounded to a Double; it grows with U
'
' RETURNS
'   Boolean
'     TRUE  => Residual is set
'     FALSE => U is not a normal Double below 1/2, the exponential is out of
'              range, or the pair fraction declined
'
' BEHAVIOR
'   - The factor is Exp(Sa Log U + Sb Log(1 - U) + D), D the log-gamma ratio
'     of PROB_BetaLogGammaRatioPair, every term a pair; 1 - U is an exact pair
'   - The lower tail is the factor times Sb / (Sa + Sb) times the fraction at
'     U; the upper tail is the factor times Sa / (Sa + Sb) times the fraction
'     with the shapes swapped at 1 - U; the pair fraction stops within
'     2^-PROB_BETAINV_POLISH_STOP of one
'   - Below PROB_BETAINV_DIRECT_MIN the fraction at 1 - U settles slowly or
'     not at all, so the upper tail is one minus the lower tail, as pairs
'   - The residual is the lower tail minus its target, or the target minus
'     the upper tail, subtracted as pairs
'
' ERROR POLICY
'   Nothing is raised; a piece out of its range declines (FALSE)
'
' DEPENDENCIES
'   - PROB_B64_TwoSum, PROB_B64_PairLog, PROB_B64_PairMul, PROB_B64_Field
'   - PROB_BetaLogGammaRatioPair, PROB_TryBetaPairExp
'   - PROB_TryBetaContinuedFractionPair
'   - PROB_BP_Add, PROB_BP_Mul, PROB_BP_Div, PROB_BP_Sum
'
' NOTES
'   Modelled Double by Double in benchmark/beta_inverse_pair_polish/
'   pair_model.py (residual)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim YH                  As Double          '1 - U, high part
    Dim YL                  As Double          '1 - U, low part
    Dim LH                  As Double          'A logarithm, high part
    Dim LL                  As Double          'A logarithm, low part
    Dim EH                  As Double          'Exponent, high part
    Dim EL                  As Double          'Exponent, low part
    Dim TH                  As Double          'Working value, high part
    Dim TL                  As Double          'Working value, low part
    Dim FH                  As Double          'Factor, then tail, high part
    Dim FL                  As Double          'Factor, then tail, low part
    Dim SH                  As Double          'Sa + Sb, high part
    Dim SL                  As Double          'Sa + Sb, low part
    Dim QH                  As Double          'Shape ratio, high part
    Dim QL                  As Double          'Shape ratio, low part
    Dim CH                  As Double          'Fraction, high part
    Dim CL                  As Double          'Fraction, low part
    Dim RH                  As Double          'Residual, high part
    Dim RL                  As Double          'Residual, low part
    Dim UseLower            As Boolean         'The fraction of the lower tail is used

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Decline an iterate that is not a normal Double below 1/2
        If Not (U < 0.5) Then Exit Function
        If PROB_B64_Field(U) < 1 Then Exit Function

'------------------------------------------------------------------------------
' COMPUTE THE FACTOR
'------------------------------------------------------------------------------
    'Form 1 - U exactly
        PROB_B64_TwoSum 1#, -U, YH, YL
    'Exponent: Sa Log U + Sb Log(1 - U) + D
        PROB_B64_PairLog U, 0#, LH, LL
        PROB_B64_PairMul LH, LL, Sa, EH, EL
        PROB_B64_PairLog YH, YL, LH, LL
        PROB_B64_PairMul LH, LL, Sb, TH, TL
        PROB_BP_Add EH, EL, TH, TL, EH, EL
        PROB_BetaLogGammaRatioPair Sa, Sb, TH, TL
        PROB_BP_Add EH, EL, TH, TL, EH, EL
    'Exponentiate
        If Not PROB_TryBetaPairExp(EH, EL, FH, FL) Then Exit Function

'------------------------------------------------------------------------------
' COMPUTE THE MATCHED TAIL
'------------------------------------------------------------------------------
    'The shape ratio and the fraction of the matched tail, or of the lower
    'tail where the upper one's fraction would be slow
        UseLower = (MatchLower Or U < PROB_BETAINV_DIRECT_MIN)
        PROB_BP_Sum Sa, Sb, SH, SL
        If UseLower Then
            PROB_BP_Div Sb, 0#, SH, SL, QH, QL
            If Not PROB_TryBetaContinuedFractionPair( _
                Sa, Sb, U, 0#, CH, CL, PROB_BETAINV_POLISH_STOP) Then Exit Function
        Else
            PROB_BP_Div Sa, 0#, SH, SL, QH, QL
            If Not PROB_TryBetaContinuedFractionPair( _
                Sb, Sa, YH, YL, CH, CL, PROB_BETAINV_POLISH_STOP) Then Exit Function
        End If
    'Tail = factor * ratio * fraction
        PROB_BP_Mul FH, FL, QH, QL, FH, FL
        PROB_BP_Mul FH, FL, CH, CL, FH, FL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Subtract as pairs, then round
        If MatchLower Then
            PROB_BP_Add FH, FL, -Target, 0#, RH, RL
        ElseIf UseLower Then
            PROB_BP_Add Target, 0#, -1#, 0#, RH, RL
            PROB_BP_Add RH, RL, FH, FL, RH, RL
        Else
            PROB_BP_Add Target, 0#, -FH, -FL, RH, RL
        End If
        Residual = RH + RL
        PROB_TryBetaInvPairResidual = True

End Function

Private Function PROB_BetaInvPolish( _
    ByVal U As Double, _
    ByVal Sa As Double, _
    ByVal Sb As Double, _
    ByVal MatchLower As Boolean, _
    ByVal Target As Double, _
    ByVal LogBetaAB As Double) _
    As Double
'
'------------------------------------------------------------------------------
'                 POLISH THE BETA INVERSE ON THE PAIR RESIDUAL
'------------------------------------------------------------------------------
' PURPOSE
'   Polishes the settled iterate of the beta inverse at small shape sums with
'   Newton steps on the residual of PROB_TryBetaInvPairResidual (#518, rule
'   R3' of the third attempt)
'
' WHY THIS EXISTS
'   Both loops of PROB_TryBetaInvRegularized settle on the binary64 residual,
'   whose noise at Sa + Sb <= PROB_LG1P_SERIES_MAX leaves the quantile up to
'   some units of p away from the nearest Double
'
' INPUTS
'   U
'     The iterate the loops settled
'
'   Sa
'     First shape of the solved member
'
'   Sb
'     Second shape; Sa + Sb <= PROB_LG1P_SERIES_MAX
'
'   MatchLower
'     TRUE matches the lower tail, FALSE the upper one
'
'   Target
'     The probability of the matched tail
'
'   LogBetaAB
'     Log(Beta(Sa, Sb)), for the density
'
' RETURNS
'   Double
'     The polished iterate, or U itself where a pair piece declines
'
' BEHAVIOR
'   - A Newton step V = U - r / f on the pair residual r, the density f in
'     binary64, rounded to a Double; a V outside (0, 1) ends the polish
'   - The polish ends after a step of at most PROB_BETAINV_POLISH_SPAN times
'     the spacing of the Doubles above the iterate, else steps again, at
'     most four steps in all; the residual is not evaluated after the last
'   - Any declined residual or density returns U: the polish never makes the
'     call fail
'
' ERROR POLICY
'   Nothing is raised
'
' DEPENDENCIES
'   - PROB_TryBetaInvPairResidual, PROB_BP_Adjacent, PROB_TryExp
'
' NOTES
'   Registered in benchmark/beta_inverse_one_step_polish/PREREGISTRATION.md;
'   modelled in cost_model.py (polish, variant one65536) with
'   benchmark/beta_inverse_pair_polish/pair_model.py
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim V                   As Double          'Current iterate
    Dim VNew                As Double          'Proposed iterate
    Dim Residual            As Double          'Pair residual at V
    Dim Density             As Double          'Beta density at V
    Dim StepSize            As Double          'Newton step, r / f
    Dim Small               As Boolean         'TRUE when the step ends the polish
    Dim StepIdx             As Long            'Newton step index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return U unless the polish completes
        PROB_BetaInvPolish = U
        V = U

'------------------------------------------------------------------------------
' NEWTON STEPS
'------------------------------------------------------------------------------
    'Step on the pair residual until a step is small
        For StepIdx = 1 To 4
            If Not PROB_TryBetaInvPairResidual(V, Sa, Sb, MatchLower, Target, Residual) Then Exit Function
            If Not PROB_TryExp( _
                (Sa - 1#) * Log(V) + (Sb - 1#) * Log(1# - V) - LogBetaAB, Density) Then Exit Function
            If Density <= 0# Then Exit Function
            StepSize = Residual / Density
            VNew = V - StepSize
            If Not (VNew > 0# And VNew < 1#) Then Exit For
            Small = (Abs(StepSize) <= PROB_BETAINV_POLISH_SPAN * (PROB_BP_Adjacent(V, True) - V))
            V = VNew
            If Small Then Exit For
        Next StepIdx

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the polished iterate
        PROB_BetaInvPolish = V

End Function

Private Function PROB_TryBetaInvStep( _
    ByVal Residual As Double, _
    ByVal Density As Double, _
    ByVal MatchLower As Boolean, _
    ByVal Target As Double, _
    ByRef StepSize As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                  NEWTON STEP OF THE BETA INVERSE RESCUE
'------------------------------------------------------------------------------
' PURPOSE
'   The Newton step of the rescue loop and of the re-solved small member of
'   PROB_TryBetaInvRegularized (#361): on the logarithm of the matched tail
'   while that tail is more than a factor two from its target, on the
'   residual otherwise
'
' WHY THIS EXISTS
'   Near a far tail I_U behaves like U^Sa, and Newton on it moves by about
'   U / Sa per step from the wrong side. Newton on Log(I_U) takes the same
'   function to its root in one step
'
' INPUTS
'   Residual
'     The residual at U, which grows with U
'
'   Density
'     The beta density at U; > 0
'
'   MatchLower
'     TRUE when the residual is the lower tail minus its target, FALSE when
'     it is the target minus the upper tail
'
'   Target
'     The probability of the matched tail; > 0
'
'   StepSize
'     Receives the step; the next iterate is U - StepSize
'
' RETURNS
'   Boolean
'     TRUE  => StepSize is set
'     FALSE => the step overflows; the caller bisects
'
' BEHAVIOR
'   - The matched tail is Target + Residual, or Target - Residual
'   - Outside [Target / 2, 2 * Target] the step is
'     Log(Tail / Target) * Tail / Density, its sign reversed on the upper
'     tail; inside, Residual / Density
'   - Both steps are formed through logarithms, so neither overflows
'
' ERROR POLICY
'   Nothing is raised
'
' DEPENDENCIES
'   PROB_TryExp
'
' NOTES
'   Registered in benchmark/beta_inverse_tiny_tail_correction/PREREGISTRATION.md
'
' UPDATED
'   2026-12-10
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Tail                As Double          'The matched tail at U
    Dim Ratio               As Double          'Tail / Density, or |Residual| / Density
    Dim LogRatio            As Double          'Log(Tail / Target), nonzero on the logarithmic step

'------------------------------------------------------------------------------
' FORM THE STEP
'------------------------------------------------------------------------------
    'The matched tail
        If MatchLower Then
            Tail = Target + Residual
        Else
            Tail = Target - Residual
        End If

    'On its logarithm far from the target
        If Tail > 0# And (Tail > 2# * Target Or Tail < 0.5 * Target) Then
            LogRatio = Log(Tail) - Log(Target)
            If Not PROB_TryExp( _
                Log(Tail) - Log(Density) + Log(Abs(LogRatio)), Ratio) Then Exit Function
            StepSize = Ratio
            If LogRatio < 0# Then StepSize = -Ratio
            If Not MatchLower Then StepSize = -StepSize

    'On the residual near it
        ElseIf Residual = 0# Then
            StepSize = 0#
        Else
            If Not PROB_TryExp(Log(Abs(Residual)) - Log(Density), Ratio) Then Exit Function
            StepSize = Ratio
            If Residual < 0# Then StepSize = -Ratio
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report the step
        PROB_TryBetaInvStep = True

End Function

Private Function PROB_BetaInvReorient( _
    ByVal U As Double, _
    ByVal Sa As Double, _
    ByVal Sb As Double, _
    ByVal Target As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'             RE-SOLVE THE SMALL MEMBER AFTER THE OLD ROUTINE
'------------------------------------------------------------------------------
' PURPOSE
'   Re-solves the small member of the pair on its upper tail from 1 - U of
'   the routine before #35 (#361, R2)
'
' WHY THIS EXISTS
'   Where the lower-tail target of the small member rounds to one, the beta
'   inverse runs the routine before #35, which solves for the member near one
'   and forms the small one as 1 - U, wrong by 2^-52 / (1 - U). That error
'   reached 1.1E-8 in the F quantile (benchmark/beta_inverse_tiny_tail_regime)
'
' INPUTS
'   U
'     The seed: 1 - U of the old routine, in (0, 1/2]
'
'   Sa
'     First shape of the small member
'
'   Sb
'     Second shape of the small member
'
'   Target
'     The upper-tail probability of the small member; > 0
'
'   Result
'     Receives the re-solved member when the function returns TRUE
'
' RETURNS
'   Boolean
'     TRUE  => Result holds the member
'     FALSE => a residual or a density declined, an iterate left (0, 1), or
'              no step settled within PROB_BETAINV_REORIENT_ITER; the caller
'              keeps the old routine's answer
'
' BEHAVIOR
'   - Newton steps on the residual of PROB_TryBetaInvResidual, upper tail,
'     with the step of PROB_TryBetaInvStep and the density through
'     PROB_Log1p(-V): Log(1 - V) loses 2^-52 / V, which Sb then multiplies
'   - Settles on the first step of at most 2^-52 times the iterate, and
'     returns the iterate after it
'
' ERROR POLICY
'   Nothing is raised
'
' DEPENDENCIES
'   - PROB_TryBetaInvResidual, PROB_TryBetaInvStep, PROB_LogBeta, PROB_TryExp,
'     PROB_Log1p
'
' NOTES
'   Registered in benchmark/beta_inverse_tiny_tail_correction/PREREGISTRATION.md
'
' UPDATED
'   2026-12-10
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogBetaAB           As Double          'Log(Beta(Sa, Sb))
    Dim V                   As Double          'Current iterate
    Dim Residual            As Double          'Residual at V
    Dim Density             As Double          'Beta density at V
    Dim StepSize            As Double          'Newton step
    Dim FailMsg             As String          'Failure description of a declined residual, unused
    Dim StepIdx             As Long            'Newton step index

'------------------------------------------------------------------------------
' NEWTON STEPS
'------------------------------------------------------------------------------
    'Step until a step is below the spacing of the Doubles at V
        LogBetaAB = PROB_LogBeta(Sa, Sb)
        V = U

        For StepIdx = 1 To PROB_BETAINV_REORIENT_ITER
            If Not (V > 0# And V < 1#) Then Exit Function
            If Not PROB_TryBetaInvResidual(V, Sa, Sb, False, Target, Residual, FailMsg) Then Exit Function
            If Not PROB_TryExp( _
                (Sa - 1#) * Log(V) + (Sb - 1#) * PROB_Log1p(-V) - LogBetaAB, Density) Then Exit Function
            If Density <= 0# Then Exit Function
            If Not PROB_TryBetaInvStep(Residual, Density, False, Target, StepSize) Then Exit Function

            If Abs(StepSize) <= PROB_MACH_EPS * V Then
                V = V - StepSize
                If Not (V > 0# And V < 1#) Then Exit Function
                Result = V
                PROB_BetaInvReorient = True
                Exit Function
            End If

            V = V - StepSize
        Next StepIdx

End Function

Private Function PROB_BP_Adjacent( _
    ByVal U As Double, _
    ByVal Upward As Boolean) _
    As Double
'
'==============================================================================
' PROB_BP_Adjacent
'------------------------------------------------------------------------------
' PURPOSE
'   The Double next to a positive finite U, above or below it, by its bit
'   pattern. Used by the beta inverse: its stagnation guard (#35) and the
'   neighbour comparison of its binary64 loop (#359).
'==============================================================================
'
    Dim Number              As PROB_DD_Number  'U as eight bytes
    Dim Words               As PROB_DD_Words   'The same bytes as two Longs

    Number.Value = U
    LSet Words = Number
    If Upward Then
        If Words.Low = -1 Then
            Words.Low = 0
            Words.High = Words.High + 1
        ElseIf Words.Low = &H7FFFFFFF Then
            Words.Low = &H80000000
        Else
            Words.Low = Words.Low + 1
        End If
    Else
        If Words.Low = 0 Then
            Words.Low = -1
            Words.High = Words.High - 1
        ElseIf Words.Low = &H80000000 Then
            Words.Low = &H7FFFFFFF
        Else
            Words.Low = Words.Low - 1
        End If
    End If
    LSet Number = Words
    PROB_BP_Adjacent = Number.Value
End Function

Public Function PROB_TryBetaInvRegularized( _
    ByVal Probability As Double, _
    ByVal ComplementProbability As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef ResultX As Double, _
    ByRef ResultY As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                    INVERT THE REGULARIZED INCOMPLETE BETA
'------------------------------------------------------------------------------
' PURPOSE
'   Solves I_X(A, B) = Probability for X in (0, 1), returning both X and its
'   complement Y = 1 - X
'
' WHY THIS EXISTS
'   The Beta, F and Student t quantiles share one inverse. It returns both X
'   and Y so that callers such as the F quantile, which needs X / Y, do not
'   have to re-derive the small one by subtraction. This is what lets F.INV
'   reach 1E+34
'
' INPUTS
'   Probability
'     Lower-tail probability to match
'
'   ComplementProbability
'     Its complement; Probability + ComplementProbability = 1 in exact
'     arithmetic. The caller supplies it because 1 - Probability is exact
'     only when Probability >= 0.5 (Sterbenz), and the far tail depends on it
'
'   A
'     First shape; A > 0
'
'   B
'     Second shape; B > 0
'
'   ResultX
'     Receives X
'
'   ResultY
'     Receives Y = 1 - X
'
'   FailMsg
'     Receives the failure description when the function returns FALSE
'
' RETURNS
'   Boolean
'     TRUE  => ResultX and ResultY hold the solution.
'     FALSE => an inner incomplete beta evaluation failed, Newton/bisection did
'              not settle within PROB_INV_MAX_ITER, or (both shapes below one)
'              no representable interior quantile exists; FailMsg says which.
'
' BEHAVIOR
'   - Solves for the smaller member of the pair (X, Y): the member below 1/2,
'     decided by one binary64 evaluation at 1/2. The other member is then 1 minus a
'     number below 1/2 and loses nothing (#35). Solving for the larger member
'     left the small one as 1 - U, wrong by 2^-52 / U.
'   - Forms the residual on whichever probability tail is the smaller, and
'     computes that tail directly (PROB_TryBetaTailsPair). Without this the
'     upper tail loses everything: I_X - Probability with both near 1 is pure
'     cancellation.
'   - Two loops (#359). The first is Newton on the binary64 residual, its
'     fraction stopped at PROB_BETAINV_FAST_EPS. An iterate it settles below
'     the mean, (Sa + 1) / (Sa + Sb + 2), is compared with its two adjacent
'     Doubles and the one with the smallest residual is returned: there the
'     fraction's argument is the iterate itself and pair arithmetic adds
'     nothing the result keeps. An iterate at or above the mean, where the
'     argument is 1 - U, or one the first loop does not settle within
'     PROB_BETAINV_FAST_ITER steps or cannot evaluate, goes to the second
'     loop, which carries the fraction and its argument as pairs.
'   - In the second loop a Newton step that returns the current iterate
'     settles when the two adjacent Doubles bracket the root and neither has
'     a smaller residual.
'   - Where the lower-tail target of the member chosen that way rounds to
'     one, or the evaluation at 1/2 fails, the routine before #35 answers
'     unchanged: it solves on the smaller
'     probability tail with PROB_TryBetaRegularized and no stagnation guard.
'   - Seeds from the AS 109 normal approximation when A > 1 and B > 1, and from
'     the leading series term otherwise, then runs Newton's method safeguarded by
'     a bisection bracket, which cannot diverge.
'   - Where Sa + Sb <= PROB_LG1P_SERIES_MAX, outside the routine before #35,
'     the settled iterate is polished on the matched tail computed in pair
'     arithmetic (PROB_BetaInvPolish, #518): Newton steps, then the best of
'     the iterate and its two adjacent Doubles.
'   - In both loops a Newton quotient Residual / Density that would overflow
'     is unusable, as a zero density is, and the step bisects (#361, R3).
'   - Where the safeguarded loop does not settle, a rescue loop starts again
'     from the seed with Newton steps on the logarithm of the matched tail
'     while that tail is more than a factor two from its target (#361, R1).
'     Only a call that would otherwise fail reaches it.
'   - Where the routine before #35 answered because the lower-tail target of
'     the small member rounds to one, that member is re-solved on its upper
'     tail from the answer (PROB_BetaInvReorient, #361, R2); a decline keeps
'     the answer.
'
' ERROR POLICY
'   Predictable numerical failure is reported through FALSE and FailMsg.
'   Nothing is raised
'
' DEPENDENCIES
'   - PROB_NormalInvCDFRaw, PROB_LogBeta, PROB_TryExp
'   - PROB_TryBetaTailsPair, PROB_TryBetaInvResidual, PROB_BP_Adjacent
'   - PROB_TryBetaRegularized, PROB_BetaInvPolish
'   - PROB_TryBetaInvStep, PROB_BetaInvReorient
'
' NOTES
'   Candidate P4 of benchmark/f_inverse_large_df_study/fix_comparison, under
'   the accuracy tiers of #327, with the binary64 first loop of candidate S
'   of benchmark/f_inverse_large_df_study/cost. R1 to R3 are registered in
'   benchmark/beta_inverse_tiny_tail_correction/PREREGISTRATION.md.
'
' UPDATED
'   2026-12-10
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SolveDirect         As Boolean         'TRUE when solving for X, FALSE for Y
    Dim MatchLower          As Boolean         'TRUE when the residual is on the lower tail of U
    Dim TargetLower         As Double          'Lower-tail probability of the solved member
    Dim TargetUpper         As Double          'Upper-tail probability of the solved member
    Dim HalfLower           As Double          'I_(1/2)(A, B)
    Dim HalfUpper           As Double          'Its complement, unused
    Dim Below               As Double          'The Double below U
    Dim Above               As Double          'The Double above U
    Dim ResidualBelow       As Double          'Residual at Below
    Dim ResidualAbove       As Double          'Residual at Above
    Dim Stagnated           As Boolean         'TRUE when the stagnation guard settles
    Dim Legacy              As Boolean         'TRUE where the routine before #35 answers
    Dim Ibeta               As Double          'I_U(Sa, Sb), on the legacy path
    Dim RoundTrip           As Double          'Forward probability at the root
    Dim TailMass            As Double          'Min(Probability, Complement)
    Dim Sa                  As Double          'Shape parameter of the solved tail
    Dim Sb                  As Double          'Other shape parameter
    Dim Target              As Double          'Probability mass being matched
    Dim LogBetaAB           As Double          'Log(Beta(Sa, Sb))
    Dim U                   As Double          'Current iterate
    Dim UNew                As Double          'Proposed iterate
    Dim Low                 As Double          'Bisection lower bound
    Dim High                As Double          'Bisection upper bound
    Dim Residual            As Double          'Signed distance of the matched tail from its target
    Dim Density             As Double          'Beta density at U
    Dim LogDensity          As Double          'Log of the beta density at U
    Dim LogSeed             As Double          'Log of the series-inverted seed
    Dim Z                   As Double          'Normal seed
    Dim R                   As Double          'AS 109 working value
    Dim S1                  As Double          'AS 109 working value
    Dim S2                  As Double          'AS 109 working value
    Dim HH                  As Double          'AS 109 working value
    Dim W                   As Double          'AS 109 working value
    Dim ExpTwoW             As Double          'Exp(2 * W), overflow-guarded seed factor
    Dim Converged           As Boolean         'TRUE once the iterate has settled
    Dim IterIdx             As Long            'Iteration index
    Dim Mean                As Double          '(Sa + 1) / (Sa + Sb + 2), where the forward function reflects
    Dim MatchTarget         As Double          'Target of the matched tail
    Dim FastSettled         As Boolean         'TRUE once the binary64 loop has settled
    Dim FastFailed          As Boolean         'TRUE when the binary64 loop could not evaluate
    Dim Best                As Double          'Smallest binary64 residual among U and its neighbours, in magnitude
    Dim BestU               As Double          'Where it is attained
    Dim HalfFailed          As Boolean         'TRUE when the evaluation at 1/2 failed
    Dim Reorient            As Boolean         'TRUE where R2 may re-solve the small member (#361)
    Dim NewSa               As Double          'First shape of the small member, #35 orientation
    Dim NewSb               As Double          'Second shape of the small member, #35 orientation
    Dim NewTarget           As Double          'Upper-tail target of the small member
    Dim Seed                As Double          'The seed, kept for the rescue loop (#361)
    Dim StepSize            As Double          'Newton step of the rescue loop
    Dim V                   As Double          'The small member re-solved by R2

'------------------------------------------------------------------------------
' HANDLE BOUNDARIES
'------------------------------------------------------------------------------
    'Return boundary values exactly
        If Probability <= 0# Then
            ResultX = 0#
            ResultY = 1#
            PROB_TryBetaInvRegularized = True
            Exit Function
        End If

        If ComplementProbability <= 0# Then
            ResultX = 1#
            ResultY = 0#
            PROB_TryBetaInvRegularized = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' ORIENT ONTO THE SMALLER MEMBER
'------------------------------------------------------------------------------
    'Solve for X when X <= 1/2, that is when Probability <= I_(1/2)(A, B), and
    'for Y otherwise: the member solved for is the small one (#35)
    'An evaluation at 1/2 that fails decides nothing: the routine before #35
    'did not make it, and answers instead (below)
        HalfFailed = Not PROB_TryBetaTailsPair(0.5, A, B, HalfLower, HalfUpper, FailMsg, True)
        Legacy = HalfFailed
        If Legacy Then
            FailMsg = vbNullString
            HalfLower = 0#
        End If

        If Probability <= HalfLower Then
            SolveDirect = True
            Sa = A
            Sb = B
            TargetLower = Probability
            TargetUpper = ComplementProbability
        Else
            SolveDirect = False
            Sa = B
            Sb = A
            TargetLower = ComplementProbability
            TargetUpper = Probability
        End If

    'Where the solved member's lower-tail target rounds to one - a probability
    'or a complement within 2^-53 of zero whose quantile lies on the far side
    'of 1/2 - the rule of #35 was never validated and its seed has no
    'information. There the routine is the one before #35, unchanged: solve
    'on the smaller probability tail with the binary64 forward function
    'Keep the small member of this orientation: where the old routine
    'answers, it is re-solved from that answer (#361, R2)
        If TargetLower >= 1# And Not HalfFailed Then
            Reorient = True
            NewSa = Sa
            NewSb = Sb
            NewTarget = TargetUpper
        End If

        If TargetLower >= 1# Then Legacy = True
        If Legacy Then
            If Probability <= ComplementProbability Then
                SolveDirect = True
                Sa = A
                Sb = B
                TargetLower = Probability
                TargetUpper = ComplementProbability
            Else
                SolveDirect = False
                Sa = B
                Sb = A
                TargetLower = ComplementProbability
                TargetUpper = Probability
            End If
        End If

    'Match the smaller probability tail of the solved member, so the residual
    'keeps its relative precision. The seed uses the lower tail either way
        MatchLower = (TargetLower <= TargetUpper)
        Target = TargetLower

    'Cache the log-beta for the density evaluations
        LogBetaAB = PROB_LogBeta(Sa, Sb)

'------------------------------------------------------------------------------
' SEED
'------------------------------------------------------------------------------
    'Use the AS 109 normal approximation when both shapes exceed one
        If Sa > 1# And Sb > 1# Then
            Z = PROB_NormalInvCDFRaw(Target)
            R = (Z * Z - 3#) / 6#
            S1 = 1# / (2# * Sa - 1#)
            S2 = 1# / (2# * Sb - 1#)
            HH = 2# / (S1 + S2)
            W = Z * Sqr(HH + R) / HH - (S2 - S1) * (R + 5# / 6# - 2# / (3# * HH))
            'Guard this exponential; the seed clamp below
            'recovers U on any failure
            If PROB_TryExp(2# * W, ExpTwoW) Then U = Sa / (Sa + Sb * ExpTwoW)
    'Otherwise invert the leading series term I_U ~ U^Sa / (Sa * Beta(Sa, Sb))
        Else
            LogSeed = (Log(Target) + Log(Sa) + LogBetaAB) / Sa
            If Not PROB_TryExp(LogSeed, U) Then U = 0.5
        End If

    'Force the seed strictly inside the open unit interval
        If U <= 0# Or U >= 1# Or Not PROB_IsFinite(U) Then U = 0.5 * Target + 0.25

    'Keep it for the rescue loop
        Seed = U

'------------------------------------------------------------------------------
' BINARY64 NEWTON
'------------------------------------------------------------------------------
    'The first loop (#359): the residual from the binary64 fraction. A failed
    'evaluation is not a failure of the call; the pair loop takes over
        Mean = (Sa + 1#) / (Sa + Sb + 2#)
        MatchTarget = TargetUpper
        If MatchLower Then MatchTarget = TargetLower

        If Not Legacy Then
            Low = 0#
            High = 1#

            For IterIdx = 1 To PROB_BETAINV_FAST_ITER
                If Not PROB_TryBetaInvResidual( _
                    U, Sa, Sb, MatchLower, MatchTarget, Residual, FailMsg, True) Then
                    FastFailed = True
                    Exit For
                End If

                If Residual < 0# Then
                    If U > Low Then Low = U
                Else
                    If U < High Then High = U
                End If

                Density = 0#
                If U > 0# And U < 1# Then
                    LogDensity = (Sa - 1#) * Log(U) + (Sb - 1#) * Log(1# - U) - LogBetaAB
                    If Not PROB_TryExp(LogDensity, Density) Then Density = 0#
                End If

                'A quotient that would overflow is unusable too (#361, R3)
                If Density > 0# And Density < 1# Then
                    If Abs(Residual) > Density * PROB_DOUBLE_MAX Then Density = 0#
                End If

                If Density <= 0# Then
                    UNew = 0.5 * (Low + High)
                Else
                    UNew = U - Residual / Density
                    If UNew <= Low Or UNew >= High Then UNew = 0.5 * (Low + High)
                End If

                If Abs(UNew - U) <= PROB_MACH_EPS * Abs(UNew) Or UNew = U Then
                    U = UNew
                    FastSettled = True
                    Exit For
                End If

                U = UNew
            Next IterIdx

    'Below the mean: keep the best of the settled Double and its neighbours
            If FastSettled And U > 0# And U < Mean Then
                BestU = U
                Below = PROB_BP_Adjacent(U, False)
                Above = PROB_BP_Adjacent(U, True)

                If Not PROB_TryBetaInvResidual( _
                    U, Sa, Sb, MatchLower, MatchTarget, Residual, FailMsg, True) Then
                    FastFailed = True
                Else
                    Best = Abs(Residual)
                End If

                If Below > 0# And Not FastFailed Then
                    If Not PROB_TryBetaInvResidual( _
                        Below, Sa, Sb, MatchLower, MatchTarget, ResidualBelow, FailMsg, True) Then
                        FastFailed = True
                    ElseIf Abs(ResidualBelow) < Best Then
                        BestU = Below
                        Best = Abs(ResidualBelow)
                    End If
                End If

                If Above < Mean And Not FastFailed Then
                    If Not PROB_TryBetaInvResidual( _
                        Above, Sa, Sb, MatchLower, MatchTarget, ResidualAbove, FailMsg, True) Then
                        FastFailed = True
                    ElseIf Abs(ResidualAbove) < Best Then
                        BestU = Above
                    End If
                End If

                If Not FastFailed Then
                    U = BestU
                    Converged = True
                End If
            End If

            If FastFailed Then FailMsg = vbNullString
            If U <= 0# Or U >= 1# Then U = 0.5 * Target + 0.25
        End If

'------------------------------------------------------------------------------
' SAFEGUARDED NEWTON
'------------------------------------------------------------------------------
    'The pair loop, from the iterate the first loop left; on the legacy path
    'the only loop. Not entered when the first loop has answered
    'Initialize the bracket
        Low = 0#
        High = 1#

    'Iterate
        For IterIdx = 1 To PROB_INV_MAX_ITER
            If Converged Then Exit For

            'Evaluate the objective on the matched tail
            If Legacy Then
                If Not PROB_TryBetaRegularized(U, 1# - U, Sa, Sb, Ibeta, FailMsg) Then Exit Function
                Residual = Ibeta - Target
            ElseIf MatchLower Then
                If Not PROB_TryBetaInvResidual( _
                    U, Sa, Sb, True, TargetLower, Residual, FailMsg) Then Exit Function
            Else
                If Not PROB_TryBetaInvResidual( _
                    U, Sa, Sb, False, TargetUpper, Residual, FailMsg) Then Exit Function
            End If

            'Tighten the bracket; the residual is increasing in U
            If Residual < 0# Then
                If U > Low Then Low = U
            Else
                If U < High Then High = U
            End If

            'Evaluate the beta density, the derivative of the objective
            Density = 0#
            If U > 0# And U < 1# Then
                LogDensity = (Sa - 1#) * Log(U) + (Sb - 1#) * Log(1# - U) - LogBetaAB
                If Not PROB_TryExp(LogDensity, Density) Then Density = 0#
            End If

            'A quotient that would overflow is unusable too (#361, R3)
            If Density > 0# And Density < 1# Then
                If Abs(Residual) > Density * PROB_DOUBLE_MAX Then Density = 0#
            End If

            'Take a Newton step, falling back to bisection when it is unusable
            Stagnated = False
            If Density <= 0# Then
                UNew = 0.5 * (Low + High)
            Else
                UNew = U - Residual / Density

            'A step that returns U itself: settle when the two adjacent
            'Doubles bracket the root and neither has a smaller residual.
            'Checked before the bracket test, which would otherwise send a
            'settled iterate on a distant bisection
                If Not Legacy And UNew = U And U > 0# And U < 1# Then
                    Below = PROB_BP_Adjacent(U, False)
                    Above = PROB_BP_Adjacent(U, True)
                    If Below > 0# And Above < 1# Then
                        If MatchLower Then
                            If Not PROB_TryBetaInvResidual( _
                                Below, Sa, Sb, True, TargetLower, ResidualBelow, FailMsg) Then Exit Function
                            If Not PROB_TryBetaInvResidual( _
                                Above, Sa, Sb, True, TargetLower, ResidualAbove, FailMsg) Then Exit Function
                        Else
                            If Not PROB_TryBetaInvResidual( _
                                Below, Sa, Sb, False, TargetUpper, ResidualBelow, FailMsg) Then Exit Function
                            If Not PROB_TryBetaInvResidual( _
                                Above, Sa, Sb, False, TargetUpper, ResidualAbove, FailMsg) Then Exit Function
                        End If
                        If ResidualBelow <= Residual And Residual <= ResidualAbove Then
                            If ResidualBelow <= 0# And 0# <= ResidualAbove Then
                                If Abs(Residual) <= Abs(ResidualBelow) And _
                                   Abs(Residual) <= Abs(ResidualAbove) Then Stagnated = True
                            End If
                        End If
                    End If
                End If

                If Not Stagnated Then
                    If UNew <= Low Or UNew >= High Then UNew = 0.5 * (Low + High)
                End If
            End If

            'Return on convergence, including the case where the iterate has
            'settled onto a single Double and can no longer move
            If Abs(UNew - U) <= PROB_MACH_EPS * Abs(UNew) Or UNew = U Then
                U = UNew
                Converged = True
                Exit For
            End If

            'Advance
            U = UNew
        Next IterIdx

'------------------------------------------------------------------------------
' RESCUE
'------------------------------------------------------------------------------
    'Where the safeguarded loop has not settled, start again from the seed
    '(#361, R1). Newton on I_U, which behaves like U^Sa, moves by about
    'U / Sa per step from the wrong side; Newton on its logarithm does not.
    'The residual is the one of the loop that failed. A step of at most
    '2^-52 times U settles before the bracket test, not after it
        If Not Converged Then
            U = Seed
            Low = 0#
            High = 1#
            If Legacy Then MatchTarget = Target

            For IterIdx = 1 To PROB_INV_MAX_ITER
                If Legacy Then
                    If Not PROB_TryBetaRegularized(U, 1# - U, Sa, Sb, Ibeta, FailMsg) Then Exit Function
                    Residual = Ibeta - Target
                ElseIf Not PROB_TryBetaInvResidual( _
                    U, Sa, Sb, MatchLower, MatchTarget, Residual, FailMsg) Then
                    Exit Function
                End If

                If Residual < 0# Then
                    If U > Low Then Low = U
                Else
                    If U < High Then High = U
                End If

                Density = 0#
                If U > 0# And U < 1# Then
                    LogDensity = (Sa - 1#) * Log(U) + (Sb - 1#) * Log(1# - U) - LogBetaAB
                    If Not PROB_TryExp(LogDensity, Density) Then Density = 0#
                End If

                If Density <= 0# Then
                    UNew = 0.5 * (Low + High)
                ElseIf Not PROB_TryBetaInvStep( _
                    Residual, Density, MatchLower Or Legacy, MatchTarget, StepSize) Then
                    UNew = 0.5 * (Low + High)
                Else
                    If Abs(StepSize) <= PROB_MACH_EPS * U Then
                        Converged = True
                        Exit For
                    End If
                    UNew = U - StepSize
                    If UNew <= Low Or UNew >= High Then UNew = 0.5 * (Low + High)
                End If

                If Abs(UNew - U) <= PROB_MACH_EPS * Abs(UNew) Or UNew = U Then
                    U = UNew
                    Converged = True
                    Exit For
                End If

                U = UNew
            Next IterIdx
        End If

'------------------------------------------------------------------------------
' REPORT NON-CONVERGENCE
'------------------------------------------------------------------------------
    'Never return an unsettled iterate
        If Not Converged Then
            FailMsg = "Incomplete beta inverse failed to converge in " & _
                      PROB_INV_MAX_ITER & " iterations for A = " & A & ", B = " & B
            Exit Function
        End If

'------------------------------------------------------------------------------
' RE-SOLVE THE SMALL MEMBER
'------------------------------------------------------------------------------
    'Where the old routine answered because the lower-tail target of the small
    'member rounds to one, its 1 - U is wrong by 2^-52 / (1 - U). Re-solve
    'that member on its upper tail from 1 - U (#361, R2); a decline keeps
    'the answer
        If Legacy And Reorient And U > 0.5 Then
            If PROB_BetaInvReorient(1# - U, NewSa, NewSb, NewTarget, V) Then
                SolveDirect = Not SolveDirect
                U = V
            End If
        End If

'------------------------------------------------------------------------------
' POLISH ON THE PAIR RESIDUAL
'------------------------------------------------------------------------------
    'At small shape sums polish the settled iterate on the matched tail in
    'pair arithmetic (#518, rule R3); a declined piece keeps it
        If Not Legacy And Sa + Sb <= PROB_LG1P_SERIES_MAX Then
            U = PROB_BetaInvPolish(U, Sa, Sb, MatchLower, MatchTarget, LogBetaAB)
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Unwind the orientation, keeping the small side exact
        If SolveDirect Then
            ResultX = U
            ResultY = 1# - U
        Else
            ResultX = 1# - U
            ResultY = U
        End If

'------------------------------------------------------------------------------
' VALIDATE REPRESENTABILITY
'------------------------------------------------------------------------------
    'For sufficiently small shapes the distribution is numerically
    'indistinguishable in binary64 from a two-point limit whose interior CDF
    'plateau is about B / (A + B). Away from that plateau the mathematical
    'quantile lies below the smallest positive Double, or closer to one than the
    'nearest representable interior Double, so no interior root exists to
    'return. Verify the solved root reproduces the requested probability and
    'report the boundary explicitly instead of returning an arbitrary interior
    'value. Checked only when both shapes are below one - the only regime where
    'the collapse occurs - so the common path is unaffected.
    'See BetaInverse.InteriorQuantileRepresentability.
        If A < 1# And B < 1# Then

            If Not PROB_TryBetaRegularized( _
                ResultX, ResultY, A, B, RoundTrip, FailMsg) Then Exit Function

            TailMass = Probability
            If ComplementProbability < TailMass Then TailMass = ComplementProbability

            If Abs(RoundTrip - Probability) > _
               PROB_BETAINV_ROUNDTRIP_TOL * TailMass Then

                FailMsg = "No representable interior quantile: with A = " & A & _
                          " and B = " & B & " the distribution collapses to its" & _
                          " two-point limit in binary64, so the quantile for" & _
                          " probability " & Probability & " is not representable"
                Exit Function

            End If

        End If

    'Return success
        PROB_TryBetaInvRegularized = True

End Function

'==============================================================================
' REGULARIZED INCOMPLETE GAMMA
'==============================================================================

Public Function PROB_TryGammaRegularizedP( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Computes the regularized Gamma P tail through the scaled two-Double pair.
' PRECONDITION
'   Finite A > 0 and X >= 0. X = 0 is returned exactly.
' METHOD
'   Lower Q is reconstructed directly from log P, before binary64 rounding.
'   The frozen wide kernel handles the region outside the extended interior.
'   Where the pair reaches its 100000-iteration cap, the binary64 series or
'   continued fraction answers instead: the pair stops at 2^-68 and 2^-101, so
'   near X = A it caps from A of about 1.07E8, and just above X = A + 1 from
'   about 3.3E11, where the binary64 route still converges. That fallback
'   forms the complement, Q = 1 - P below X = A + 1 and P = 1 - Q above it.
'   It is the one place the lower branch forms 1 - P (#24), and it adds no
'   amplification: the pair caps only for A above about 1.07E8, where
'   P(A, A + 1) is about 0.5, so the complemented tail is at least about 0.5.
' ERROR POLICY
'   False clears Result and reports invalid inputs, arithmetic failure or cap.
'   The cap diagnostic keeps the established 100000-iteration wording.
'   An unexpected runtime error propagates to the caller.
' UPDATED
'   2026-11-09 - #24: the fallback's complement is bounded and documented.
'==============================================================================
    Dim P As Double, Q As Double, Value As Double
    Result = 0#: FailMsg = ""
    If Not PROB_DD_WG_Pair(A, X, P, Q, FailMsg) Then
        If InStr(1, FailMsg, "continued fraction cap 100000", vbBinaryCompare) > 0 _
            Or InStr(1, FailMsg, "lower series cap 100000", vbBinaryCompare) > 0 Then
            FailMsg = ""
            If X < A + 1# Then
                If Not PROB_TryGammaSeriesP(A, X, Value, FailMsg) Then Exit Function
            Else
                If Not PROB_TryGammaContinuedFractionQ(A, X, Value, FailMsg) Then Exit Function
                Value = 1# - Value
            End If
            If Value < 0# Then Value = 0#
            If Value > 1# Then Value = 1#
            Result = Value
            PROB_TryGammaRegularizedP = True
        ElseIf Len(FailMsg) = 0 Then
            FailMsg = "Gamma kernel requires finite A > 0 and X >= 0"
        End If
        Exit Function
    End If
    If Not PROB_IsFinite(P) Or P < 0# Or P > 1# Then
        FailMsg = "Gamma kernel produced an invalid probability"
        Exit Function
    End If
    Result = P
    PROB_TryGammaRegularizedP = True
End Function

Public Function PROB_TryGammaRegularizedQ( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PURPOSE
'   Computes the regularized Gamma Q tail through the scaled two-Double pair.
' PRECONDITION
'   Finite A > 0 and X >= 0. X = 0 is returned exactly.
' METHOD
'   Lower Q is reconstructed directly from log P, before binary64 rounding.
'   The frozen wide kernel handles the region outside the extended interior.
'   Where the pair reaches its 100000-iteration cap, the binary64 series or
'   continued fraction answers instead: the pair stops at 2^-68 and 2^-101, so
'   near X = A it caps from A of about 1.07E8, and just above X = A + 1 from
'   about 3.3E11, where the binary64 route still converges. That fallback
'   forms the complement, Q = 1 - P below X = A + 1 and P = 1 - Q above it.
'   It is the one place the lower branch forms 1 - P (#24), and it adds no
'   amplification: the pair caps only for A above about 1.07E8, where
'   P(A, A + 1) is about 0.5, so the complemented tail is at least about 0.5.
' ERROR POLICY
'   False clears Result and reports invalid inputs, arithmetic failure or cap.
'   The cap diagnostic keeps the established 100000-iteration wording.
'   An unexpected runtime error propagates to the caller.
' UPDATED
'   2026-11-09 - #24: the fallback's complement is bounded and documented.
'==============================================================================
    Dim P As Double, Q As Double, Value As Double
    Result = 0#: FailMsg = ""
    If Not PROB_DD_WG_Pair(A, X, P, Q, FailMsg) Then
        If InStr(1, FailMsg, "continued fraction cap 100000", vbBinaryCompare) > 0 _
            Or InStr(1, FailMsg, "lower series cap 100000", vbBinaryCompare) > 0 Then
            FailMsg = ""
            If X < A + 1# Then
                If Not PROB_TryGammaSeriesP(A, X, Value, FailMsg) Then Exit Function
                Value = 1# - Value
            Else
                If Not PROB_TryGammaContinuedFractionQ(A, X, Value, FailMsg) Then Exit Function
            End If
            If Value < 0# Then Value = 0#
            If Value > 1# Then Value = 1#
            Result = Value
            PROB_TryGammaRegularizedQ = True
        ElseIf Len(FailMsg) = 0 Then
            FailMsg = "Gamma kernel requires finite A > 0 and X >= 0"
        End If
        Exit Function
    End If
    If Not PROB_IsFinite(Q) Or Q < 0# Or Q > 1# Then
        FailMsg = "Gamma kernel produced an invalid probability"
        Exit Function
    End If
    Result = Q
    PROB_TryGammaRegularizedQ = True
End Function

Public Function PROB_TryGammaRoutedP( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaRoutedP
'------------------------------------------------------------------------------
' PURPOSE
'   The regularized Gamma P tail for the public families (#314): from the
'   binary64 route wherever its directly computed tail can be trusted, from
'   the double-double entry point PROB_TryGammaRegularizedP everywhere else.
'
' THE RULE
'   Registered in benchmark/gamma_route_study/FAST_ROUTE_PREREGISTRATION.md,
'   for finite A > 0 and X > 0:
'
'     X < A + 1   the lower series gives P. It is returned when it lies in
'                 [PROB_GAMMA_FAST_FLOOR, 1].
'     otherwise   the continued fraction gives Q. P = 1 - Q is returned when
'                 Q lies in [0, PROB_GAMMA_FAST_UPPER_MAX].
'
'   Any other value, a routine that declines, a shape above
'   PROB_GAMMA_FAST_MAX_SHAPE and every other argument are delegated, with
'   the kernel's own cap fallback and error policy.
'
' ACCURACY
'   Held to the guarantee tier of #327, 1E-13 relative; the fit and the
'   holdout of the route study measured a few 1E-15. The double-double entry
'   point stays correctly rounded where it answers.
'
' INPUTS
'   A         Shape, finite and positive
'   X         Standardized argument, finite and non-negative
'
' RETURNS
'   Boolean
'     TRUE  => Result holds P(A, X).
'     FALSE => The kernel refused the arguments or failed (FailMsg set).
'
' DEPENDENCIES
'   - PROB_TryGammaB64SeriesP, PROB_TryGammaB64ContinuedFractionQ
'   - PROB_TryGammaRegularizedP
'
' UPDATED
'   2026-11-14
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Seam                As Double          'A + 1, rounded to a Double
    Dim Fast                As Double          'Binary64 tail
    Dim Probe               As String          'Diagnostic of a declined routine
'------------------------------------------------------------------------------
' BINARY64 ROUTE
'------------------------------------------------------------------------------
    Result = 0#: FailMsg = ""

    If PROB_IsFinite(A) And PROB_IsFinite(X) Then
        If A > 0# And A <= PROB_GAMMA_FAST_MAX_SHAPE And X > 0# Then

    'Store the seam before comparing: the fit wave showed that Excel
    'compares X with A + 1 as a Double
            Seam = A + 1#

            If X < Seam Then
                If PROB_TryGammaB64SeriesP(A, X, Fast, Probe) Then
                    If Fast >= PROB_GAMMA_FAST_FLOOR And Fast <= 1# Then
                        Result = Fast
                        PROB_TryGammaRoutedP = True
                        Exit Function
                    End If
                End If
            Else
                If PROB_TryGammaB64ContinuedFractionQ(A, X, Fast, Probe) Then
                    If Fast >= 0# And Fast <= PROB_GAMMA_FAST_UPPER_MAX Then
                        Result = 1# - Fast
                        PROB_TryGammaRoutedP = True
                        Exit Function
                    End If
                End If
            End If

        End If
    End If
'------------------------------------------------------------------------------
' DELEGATE
'------------------------------------------------------------------------------
    PROB_TryGammaRoutedP = PROB_TryGammaRegularizedP(A, X, Result, FailMsg)
End Function

Public Function PROB_TryGammaRoutedQ( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaRoutedQ
'------------------------------------------------------------------------------
' PURPOSE
'   The regularized Gamma Q tail for the public families (#314): from the
'   binary64 route wherever its directly computed tail can be trusted, from
'   the double-double entry point PROB_TryGammaRegularizedQ everywhere else.
'
' THE RULE
'   Registered in benchmark/gamma_route_study/FAST_ROUTE_PREREGISTRATION.md,
'   for finite A > 0 and X > 0:
'
'     X < A + 1   the lower series gives P. Q = 1 - P is returned when P lies
'                 in [0, PROB_GAMMA_FAST_LOWER_MAX]. Above that the complement
'                 loses relative accuracy, and the kernel forms Q from log P
'                 (#24).
'     otherwise   the continued fraction gives Q. It is returned when it lies
'                 in [PROB_GAMMA_FAST_FLOOR, PROB_GAMMA_FAST_UPPER_MAX].
'
'   Any other value, a routine that declines, a shape above
'   PROB_GAMMA_FAST_MAX_SHAPE and every other argument are delegated, with
'   the kernel's own cap fallback and error policy.
'
' ACCURACY
'   As PROB_TryGammaRoutedP.
'
' INPUTS
'   A         Shape, finite and positive
'   X         Standardized argument, finite and non-negative
'
' RETURNS
'   Boolean
'     TRUE  => Result holds Q(A, X).
'     FALSE => The kernel refused the arguments or failed (FailMsg set).
'
' DEPENDENCIES
'   - PROB_TryGammaB64SeriesP, PROB_TryGammaB64ContinuedFractionQ
'   - PROB_TryGammaRegularizedQ
'
' UPDATED
'   2026-11-14
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Seam                As Double          'A + 1, rounded to a Double
    Dim Fast                As Double          'Binary64 tail
    Dim Probe               As String          'Diagnostic of a declined routine
'------------------------------------------------------------------------------
' BINARY64 ROUTE
'------------------------------------------------------------------------------
    Result = 0#: FailMsg = ""

    If PROB_IsFinite(A) And PROB_IsFinite(X) Then
        If A > 0# And A <= PROB_GAMMA_FAST_MAX_SHAPE And X > 0# Then

    'Store the seam before comparing: the fit wave showed that Excel
    'compares X with A + 1 as a Double
            Seam = A + 1#

            If X < Seam Then
                If PROB_TryGammaB64SeriesP(A, X, Fast, Probe) Then
                    If Fast >= 0# And Fast <= PROB_GAMMA_FAST_LOWER_MAX Then
                        Result = 1# - Fast
                        PROB_TryGammaRoutedQ = True
                        Exit Function
                    End If
                End If
            Else
                If PROB_TryGammaB64ContinuedFractionQ(A, X, Fast, Probe) Then
                    If Fast >= PROB_GAMMA_FAST_FLOOR And Fast <= PROB_GAMMA_FAST_UPPER_MAX Then
                        Result = Fast
                        PROB_TryGammaRoutedQ = True
                        Exit Function
                    End If
                End If
            End If

        End If
    End If
'------------------------------------------------------------------------------
' DELEGATE
'------------------------------------------------------------------------------
    PROB_TryGammaRoutedQ = PROB_TryGammaRegularizedQ(A, X, Result, FailMsg)
End Function

Private Function PROB_TryGammaPrefactor( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Factor As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaPrefactor
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the incomplete-gamma prefactor X^A * Exp(-X) / Gamma(A) without the
'   cancellation of the literal form -X + A*Log(X) - LogGamma(A).
'
' WHY THIS EXISTS
'   The literal form subtracts two quantities of size A*Log(A) to leave a modest
'   logarithm. LogGamma carries a RELATIVE error contract, so at A = 1E12 the
'   absolute error already reaches ~2E-3, and by A = 1E16 the prefactor is wrong
'   by e^46 - a silent, catastrophic error in every probability built on it.
'   Routing through the stable Loader log-density removes the subtraction:
'
'       Log(X^A * Exp(-X) / Gamma(A)) = GammaLogPdf(X; A, scale 1) + Log(X)
'
'   because the density carries A - 1 powers of X and the prefactor carries A.
'
' INPUTS
'   A               Shape parameter, strictly positive
'   X               Evaluation point, strictly positive
'
' RETURNS
'   Boolean
'     TRUE  => Factor holds the prefactor; underflow to zero is a valid result.
'     FALSE => The log-density failed or the prefactor overflowed (FailMsg set).
'
' DEPENDENCIES
'   - PROB_TryGammaLogPdf
'   - PROB_TryExp
'
' UPDATED
'   2026-07-29 - CR-P1-02: cancellation-free incomplete-gamma prefactor
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogPdf              As Double          'Stable Gamma log-density at X
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    If Not PROB_TryGammaLogPdf(X, A, Log(X), 0#, LogPdf, FailMsg) Then
        Exit Function
    End If

    If Not PROB_TryExp(LogPdf + Log(X), Factor) Then
        FailMsg = "Incomplete gamma prefactor overflowed for A = " & A
        Exit Function
    End If
'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    PROB_TryGammaPrefactor = True
End Function

Public Function PROB_TryGammaSeriesP( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaSeriesP
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates P(A, X) by the lower incomplete gamma series expansion. Since #26
'   it is the binary64 route behind PROB_TryGammaRegularizedP and
'   PROB_TryGammaRegularizedQ where the scaled pair reaches its iteration cap.
'
' PRECONDITION
'   A > 0 and 0 < X < A + 1.
'
' RETURNS
'   Boolean
'     TRUE  => Result holds P(A, X).
'     FALSE => PROB_GAMMA_MAX_ITER was exhausted without meeting
'              PROB_GAMMA_SERIES_EPS, or the prefactor failed (FailMsg set).
'              Result is left unchanged; a partial sum is never returned.
'
' NOTE
'   The term count grows like roughly 7 * Sqr(A) at the worst point X = A. At
'   A = 800 (a chi-square with 1600 degrees of freedom) it exceeds 200 terms,
'   which is where the previous 200-iteration budget began returning silently
'   wrong answers, reaching a 37 percent error by df = 100000.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Ap                  As Double          'A plus iteration index
    Dim SumValue            As Double          'Series sum
    Dim Del                 As Double          'Series increment
    Dim Factor              As Double          'Exp(-X + A*Log(X) - LogGamma(A))
    Dim IterIdx             As Long            'Iteration index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Initialize the first term
        Ap = A
        SumValue = 1# / A
        Del = SumValue

'------------------------------------------------------------------------------
' SERIES ITERATION
'------------------------------------------------------------------------------
    'Loop over terms
        For IterIdx = 1 To PROB_GAMMA_MAX_ITER
            Ap = Ap + 1#
            Del = Del * X / Ap
            SumValue = SumValue + Del

            'Return on convergence
                If Abs(Del) <= Abs(SumValue) * PROB_GAMMA_SERIES_EPS Then
                    'Cancellation-free prefactor (CR-P1-02)
                    If Not PROB_TryGammaPrefactor(A, X, Factor, FailMsg) Then
                        Exit Function
                    End If

                    Result = SumValue * Factor
                    PROB_TryGammaSeriesP = True
                    Exit Function
                End If
        Next IterIdx

'------------------------------------------------------------------------------
' REPORT NON-CONVERGENCE
'------------------------------------------------------------------------------
    'Never return a partial sum
        FailMsg = "Incomplete gamma series failed to converge in " & _
                  PROB_GAMMA_MAX_ITER & " iterations for A = " & A
End Function

Private Function PROB_GammaSmallLogGamma1p(ByVal A As Double) As Double
'
'==============================================================================
' PROB_GammaSmallLogGamma1p
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates Log(Gamma(1+A)) with exact endpoint zeros for the small-shape Q path.
' PRECONDITION
'   0 <= A <= 1. The caller establishes this interval.
' METHOD
'   Degree-32 Taylor polynomial at 0.5 for Log(Gamma(1+A))/(A*(A-1)).
'   Exact-arithmetic truncation is bounded by 1/(8*3^32); this is not a
'   bound on the full rounded survival computation. Coefficients were generated
'   by independent 100/140-digit constructions; see issue #26, candidate B6.
' ERROR POLICY
'   No independent failure channel; finite polynomial on the stated interval.
' CALLED FROM
'   PROB_TryGammaContinuedFractionQ
' UPDATED
'   2026-11-08 - #26: B6 candidate, pending exact-source Excel validation.
'==============================================================================
    Dim Acc As Double
    Dim U As Double
    Dim Product As Double

    'Each coefficient is a two-part literal preserving the frozen binary64 value.
    Const C0 As Double = 4.83128950540981E-01 + (-1.11022302462516E-16)
    Const C1 As Double = -1.45959895914306E-01 + (-8.32667268468867E-17)
    Const C2 As Double = 6.29114010745649E-02 + (4.16333634234434E-17)
    Const C3 As Double = -3.13084875010110E-02 + (0.00000000000000E+00)
    Const C4 As Double = 1.67970986311869E-02 + (-2.08166817117217E-17)
    Const C5 As Double = -9.42562244846982E-03 + (-1.73472347597681E-18)
    Const C6 As Double = 5.44645784455033E-03 + (-3.46944695195361E-18)
    Const C7 As Double = -3.21207407719414E-03 + (3.03576608295941E-18)
    Const C8 As Double = 1.92291614029804E-03 + (-3.68628738645072E-18)
    Const C9 As Double = -1.16441447410474E-03 + (2.16840434497101E-19)
    Const C10 As Double = 7.11522258031626E-04 + (-3.25260651745651E-19)
    Const C11 As Double = -4.37995120948431E-04 + (5.42101086242752E-20)
    Const C12 As Double = 2.71277099973908E-04 + (3.79470760369927E-19)
    Const C13 As Double = -1.68894325207693E-04 + (1.89735380184963E-19)
    Const C14 As Double = 1.05623637963857E-04 + (1.35525271560688E-20)
    Const C15 As Double = -6.63135482599680E-05 + (1.35525271560688E-20)
    Const C16 As Double = 4.17769653553246E-05 + (-4.74338450462408E-20)
    Const C17 As Double = -2.63996995905211E-05 + (0.00000000000000E+00)
    Const C18 As Double = 1.67282243428494E-05 + (4.40457132572236E-20)
    Const C19 As Double = -1.06260564852470E-05 + (-3.04931861011548E-20)
    Const C20 As Double = 6.76496373796090E-06 + (-5.08219768352580E-21)
    Const C21 As Double = -4.31562117239537E-06 + (2.54109884176290E-21)
    Const C22 As Double = 2.75822905390482E-06 + (0.00000000000000E+00)
    Const C23 As Double = -1.76587736954239E-06 + (6.35274710440725E-22)
    Const C24 As Double = 1.13233727790091E-06 + (-4.02340649945793E-21)
    Const C25 As Double = -7.27150972981638E-07 + (-3.17637355220363E-22)
    Const C26 As Double = 4.67585459593438E-07 + (1.05879118406788E-22)
    Const C27 As Double = -3.01053697400556E-07 + (-5.29395592033938E-23)
    Const C28 As Double = 1.94060256838287E-07 + (-2.64697796016969E-23)
    Const C29 As Double = -1.25229209086299E-07 + (-2.11758236813575E-22)
    Const C30 As Double = 8.08948668443836E-08 + (1.32348898008484E-23)
    Const C31 As Double = -5.23064498832708E-08 + (3.97046694025453E-23)
    Const C32 As Double = 3.38519414938090E-08 + (3.97046694025453E-23)

    U = A - 0.5
    Acc = C32
    Acc = Acc * U + C31
    Acc = Acc * U + C30
    Acc = Acc * U + C29
    Acc = Acc * U + C28
    Acc = Acc * U + C27
    Acc = Acc * U + C26
    Acc = Acc * U + C25
    Acc = Acc * U + C24
    Acc = Acc * U + C23
    Acc = Acc * U + C22
    Acc = Acc * U + C21
    Acc = Acc * U + C20
    Acc = Acc * U + C19
    Acc = Acc * U + C18
    Acc = Acc * U + C17
    Acc = Acc * U + C16
    Acc = Acc * U + C15
    Acc = Acc * U + C14
    Acc = Acc * U + C13
    Acc = Acc * U + C12
    Acc = Acc * U + C11
    Acc = Acc * U + C10
    Acc = Acc * U + C9
    Acc = Acc * U + C8
    Acc = Acc * U + C7
    Acc = Acc * U + C6
    Acc = Acc * U + C5
    Acc = Acc * U + C4
    Acc = Acc * U + C3
    Acc = Acc * U + C2
    Acc = Acc * U + C1
    Acc = Acc * U + C0
    Product = A * (A - 1#)
    PROB_GammaSmallLogGamma1p = Product * Acc
End Function

Public Function PROB_TryGammaContinuedFractionQ( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaContinuedFractionQ
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates Q(A, X), the regularized upper incomplete gamma function, by the
'   modified Lentz continued fraction. Since #26 it is the binary64 route behind
'   PROB_TryGammaRegularizedP and PROB_TryGammaRegularizedQ where the scaled
'   pair reaches its iteration cap.
'
' PRECONDITION
'   A > 0 and X >= A + 1.
'
' RETURNS
'   Boolean
'     TRUE  => Result holds Q(A, X).
'     FALSE => Iteration cap or exponential failure; Result is not contractual.
' BEHAVIOR
'   For 0 < A <= 1, stop at exact 2^-52 and evaluate the same finite fraction
'   backward with the B6 split prefactor. For A > 1, retain PROB_NUM_EPS and
'   the existing forward recurrence and prefactor.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim B                   As Double          'Continued-fraction b value
    Dim c                   As Double          'Lentz c accumulator
    Dim D                   As Double          'Lentz d accumulator
    Dim h                   As Double          'Continued-fraction value
    Dim An                  As Double          'Coefficient
    Dim Del                 As Double          'Multiplicative increment
    Dim Factor              As Double          'Exp(-X + A*Log(X) - LogGamma(A))
    Dim IterIdx             As Long            'Iteration index
    Dim BackIdx             As Long            'Backward finite-fraction index
    Dim Tail                As Double          'Backward accumulator
    Dim Epsilon             As Double          'Route-specific stop
    Dim LogGamma1p          As Double          'Small-shape log gamma
    Dim Exponent            As Double          'Unscaled exponential argument
    Dim Correction          As Double          'Positive correction factor

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Initialize the continued fraction
        Epsilon = PROB_NUM_EPS
        If A <= 1# Then Epsilon = 2# ^ (-52)
        B = X + 1# - A

        If Abs(B) < PROB_FPMIN Then B = PROB_FPMIN

        c = 1# / PROB_FPMIN
        D = 1# / B
        h = D

'------------------------------------------------------------------------------
' CONTINUED FRACTION ITERATION
'------------------------------------------------------------------------------
    'Loop over continued-fraction terms
        For IterIdx = 1 To PROB_GAMMA_MAX_ITER
            An = -CDbl(IterIdx) * (CDbl(IterIdx) - A)
            B = B + 2#

            D = An * D + B
            If Abs(D) < PROB_FPMIN Then D = PROB_FPMIN

            c = B + An / c
            If Abs(c) < PROB_FPMIN Then c = PROB_FPMIN

            D = 1# / D
            Del = D * c
            h = h * Del

            'Return on convergence
                If Abs(Del - 1#) <= Epsilon Then
                    'B6 re-evaluates exactly this finite fraction, without extra terms.
                    If A <= 1# Then
                        Tail = 0#
                        For BackIdx = IterIdx To 1 Step -1
                            Tail = (-CDbl(BackIdx) * (CDbl(BackIdx) - A)) / _
                                (X + 1# - A + 2# * CDbl(BackIdx) + Tail)
                        Next BackIdx
                        h = 1# / (X + 1# - A + Tail)

                        'Q(A,X) <= Exp(-X) for A<=1; exponential underflow is safe.
                        If Not PROB_TryExp(-X, Factor) Then
                            FailMsg = "Small-shape gamma exponential failed"
                            Exit Function
                        End If
                        If Factor = 0# Then
                            Result = 0#
                            PROB_TryGammaContinuedFractionQ = True
                            Exit Function
                        End If

                        'Preserve the tested Double stores and split exponential.
                        LogGamma1p = PROB_GammaSmallLogGamma1p(A)
                        Exponent = A * Log(X) - LogGamma1p
                        If Not PROB_TryExp(Exponent, Correction) Then
                            FailMsg = "Small-shape gamma correction overflowed"
                            Exit Function
                        End If
                        Factor = A * Factor
                        Factor = Factor * Correction
                        Result = Factor * h
                        PROB_TryGammaContinuedFractionQ = True
                        Exit Function
                    End If
                    'Cancellation-free prefactor (CR-P1-02)
                    If Not PROB_TryGammaPrefactor(A, X, Factor, FailMsg) Then
                        Exit Function
                    End If

                    Result = Factor * h
                    PROB_TryGammaContinuedFractionQ = True
                    Exit Function
                End If
        Next IterIdx

'------------------------------------------------------------------------------
' REPORT NON-CONVERGENCE
'------------------------------------------------------------------------------
    'Never return a partial value
        FailMsg = "Incomplete gamma continued fraction failed to converge in " & _
                  PROB_GAMMA_MAX_ITER & " iterations for A = " & A
End Function

Public Function PROB_TryGammaInvPScaled( _
    ByVal Probability As Double, _
    ByVal ComplementProbability As Double, _
    ByVal A As Double, _
    ByVal ScaleFactor As Double, _
    ByVal OverflowMsg As String, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaInvPScaled
'------------------------------------------------------------------------------
' PURPOSE
'   Solves P(A, X / ScaleFactor) = Probability for X: the Gamma quantile at
'   its final scale (#14). A unit-scale quantile below the Double range is
'   not formed, so a final quantile that is representable is returned.
'
' PRECONDITION
'   A > 0, 0 < Probability < 1, ScaleFactor > 0 and finite, and
'   Probability + ComplementProbability = 1 in exact arithmetic.
'
' THE RULE
'   Registered in benchmark/gamma_inverse_scale_study/PREREGISTRATION_2.md.
'   The call is classified by the plain Double of PROB_TryGammaInvLogUnit,
'
'       L0 = (Log(Probability) + LogGamma(1 + A)) / A
'
'   L0 <= PROB_GAMMAINV_LOG_CROSSOVER
'       The unit quantile is at most Exp(-40), where the lower tail is its
'       leading term X^A / Gamma(A + 1) to below 4.2E-18 relative. The
'       quantile is Exp(L + Log(ScaleFactor)), formed once, with the two
'       logarithms, the quotient and the sum carried as pairs of Doubles.
'   otherwise
'       PROB_TryGammaInvP on the unit scale, then one multiplication.
'
' REPRESENTABILITY
'   Decided at the final scale only: an exponential that underflows returns
'   zero, one that overflows fails with OverflowMsg, and a subnormal result
'   is returned as it is.
'
' RETURNS
'   Boolean
'     TRUE  => Result holds the quantile at the final scale.
'     FALSE => the final quantile overflowed, or the unit-scale solver
'              failed; FailMsg says which.
'
' DEPENDENCIES
'   - PROB_TryGammaInvLogUnit, PROB_TryExp, PROB_TryMultiply
'   - PROB_GammaInvLogPair, PROB_B64_PairAdd, PROB_B64_PairDiv
'   - PROB_TryGammaInvP
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogGamma1p          As Double          'Log(Gamma(1 + A))
    Dim LogUnit             As Double          'L0, the classifying value
    Dim LH                  As Double          'Log(Probability), high part
    Dim LL                  As Double          'Log(Probability), low part
    Dim NH                  As Double          'Numerator, high part
    Dim NL                  As Double          'Numerator, low part
    Dim QH                  As Double          'Unit log-quantile, high part
    Dim QL                  As Double          'Unit log-quantile, low part
    Dim SH                  As Double          'Log(ScaleFactor), high part
    Dim SL                  As Double          'Log(ScaleFactor), low part
    Dim FH                  As Double          'Final log-quantile, high part
    Dim FL                  As Double          'Final log-quantile, low part
    Dim Expo                As Double          'Exp of the high part
    Dim Correction          As Double          'Expo times the low part
    Dim UnitQuantile        As Double          'Quantile on the unit scale
'------------------------------------------------------------------------------
' CLASSIFY
'------------------------------------------------------------------------------
    Result = 0#

    If Not PROB_TryGammaInvLogUnit(Probability, A, LogGamma1p, LogUnit, FailMsg) Then Exit Function
'------------------------------------------------------------------------------
' LOG SPACE
'------------------------------------------------------------------------------
    If LogUnit <= PROB_GAMMAINV_LOG_CROSSOVER Then
        PROB_GammaInvLogPair Probability, LH, LL
        PROB_B64_PairAdd LH, LL, LogGamma1p, 0#, NH, NL
        PROB_B64_PairDiv NH, NL, A, QH, QL
        PROB_GammaInvLogPair ScaleFactor, SH, SL
        PROB_B64_PairAdd QH, QL, SH, SL, FH, FL

    'PROB_TryExp returns zero for an underflow and fails for an overflow
        If Not PROB_TryExp(FH, Expo) Then
            FailMsg = OverflowMsg
            Exit Function
        End If

        Correction = Expo * FL
        Result = Expo + Correction
        PROB_TryGammaInvPScaled = True
        Exit Function
    End If
'------------------------------------------------------------------------------
' UNIT SCALE
'------------------------------------------------------------------------------
    If Not PROB_TryGammaInvP( _
        Probability, ComplementProbability, A, UnitQuantile, FailMsg) Then Exit Function

    If Not PROB_TryMultiply(ScaleFactor, UnitQuantile, Result) Then
        FailMsg = OverflowMsg
        Exit Function
    End If

    PROB_TryGammaInvPScaled = True
End Function

Public Function PROB_TryGammaInvLogUnit( _
    ByVal Probability As Double, _
    ByVal A As Double, _
    ByRef LogGamma1p As Double, _
    ByRef LogUnit As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaInvLogUnit
'------------------------------------------------------------------------------
' PURPOSE
'   The value the Gamma inverse classifies a call by (#14), and the
'   LogGamma(1 + A) it is formed from:
'
'       LogUnit = (Log(Probability) + LogGamma(1 + A)) / A
'
'   the logarithm of the unit-scale quantile where that quantile is tiny.
'
' PRECONDITION
'   A > 0 and 0 < Probability < 1.
'
' SOURCE OF LogGamma(1 + A)
'   A <= 1       PROB_GammaSmallLogGamma1p(A), relative to its exact zeros
'                at 0 and 1.
'   1 < A <= 2   PROB_GammaSmallLogGamma1p(A - 1) + Log(A), from
'                Gamma(1 + A) = A * Gamma(A); A - 1 is exact.
'   A > 2        PROB_TryLogGamma1p(A).
'
'   PROB_TryLogGamma1p alone is accurate to about 2E-14 of the quantile for
'   shapes between 0.1 and 2 (benchmark/gamma_inverse_scale_study/RESULT_1.md).
'
' RETURNS
'   Boolean
'     TRUE  => LogGamma1p and LogUnit are set.
'     FALSE => PROB_TryLogGamma1p failed (FailMsg set).
'
' CALLED FROM
'   - PROB_TryGammaInvPScaled
'   - benchmark/gamma_inverse_scale_study/M_STATS_PROBDIST_GIS2.bas
'==============================================================================
'
    If A <= 1# Then
        LogGamma1p = PROB_GammaSmallLogGamma1p(A)
    ElseIf A <= 2# Then
        LogGamma1p = PROB_GammaSmallLogGamma1p(A - 1#)
        LogGamma1p = LogGamma1p + Log(A)
    Else
        If Not PROB_TryLogGamma1p(A, LogGamma1p, FailMsg) Then Exit Function
    End If

    LogUnit = Log(Probability) + LogGamma1p
    LogUnit = LogUnit / A
    PROB_TryGammaInvLogUnit = True
End Function

Private Sub PROB_GammaInvLogPair( _
    ByVal V As Double, _
    ByRef LH As Double, _
    ByRef LL As Double)
'
'==============================================================================
' PROB_GammaInvLogPair
'------------------------------------------------------------------------------
' PURPOSE
'   Log(V) as a pair of Doubles, for any positive finite V (#14).
'
' BEHAVIOR
'   PROB_B64_PairLog is defined for exponent fields 1 to 2000. A subnormal
'   V, or one from 2^978, is first moved by the exact factor 2^128, and the
'   pair logarithm of that power of two is subtracted or added.
'
' DEPENDENCIES
'   - PROB_B64_PairLog, PROB_B64_PairAdd, PROB_B64_Pow2
'==============================================================================
'
    Dim Shift               As Double          '2^128
    Dim TH                  As Double          'Log(2^128), high part
    Dim TL                  As Double          'Log(2^128), low part
    Dim Moved               As Double          'V times or over 2^128

    If V >= PROB_MIN_NORMAL And V < PROB_B64_Pow2(2001) Then
        PROB_B64_PairLog V, 0#, LH, LL
        Exit Sub
    End If

    Shift = PROB_B64_Pow2(1151)
    PROB_B64_PairLog Shift, 0#, TH, TL

    If V < PROB_MIN_NORMAL Then
        Moved = V * Shift
        PROB_B64_PairLog Moved, 0#, LH, LL
        PROB_B64_PairAdd LH, LL, -TH, -TL, LH, LL
    Else
        Moved = V / Shift
        PROB_B64_PairLog Moved, 0#, LH, LL
        PROB_B64_PairAdd LH, LL, TH, TL, LH, LL
    End If
End Sub

Public Function PROB_TryGammaInvP( _
    ByVal Probability As Double, _
    ByVal ComplementProbability As Double, _
    ByVal A As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryGammaInvP
'------------------------------------------------------------------------------
' PURPOSE
'   Solves P(A, X) = Probability for X > 0.
'
' PRECONDITION
'   A > 0, 0 < Probability < 1, and
'   Probability + ComplementProbability = 1 in exact arithmetic.
'
' BEHAVIOR
'   - Drives the smaller of P and Q onto its target, so the residual never
'     consists of two nearly equal numbers being subtracted.
'   - Seeds from the Wilson-Hilferty cube-root normal approximation, then runs
'     Newton's method safeguarded by a bisection bracket.
'
' RETURNS
'   Boolean
'     TRUE  => Result holds the quantile.
'     FALSE => an inner incomplete gamma evaluation failed, Newton/bisection
'              did not settle within PROB_INV_MAX_ITER, or Probability = 1
'              (the quantile is unbounded); FailMsg says which.
'
' DEPENDENCIES
'   - PROB_NormalInvCDFRaw, PROB_LogGamma, PROB_TryExp
'   - PROB_TryGammaRoutedP, PROB_TryGammaRoutedQ (from shape
'     PROB_GAMMAINV_FAST_MIN_SHAPE)
'   - PROB_TryGammaRegularizedP, PROB_TryGammaRegularizedQ (below it)
'   - PROB_TryGammaLogPdf
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SolveLower          As Boolean         'TRUE when matching P, FALSE when matching Q
    Dim Target              As Double          'Probability mass being matched
    Dim X                   As Double          'Current iterate
    Dim XNew                As Double          'Proposed iterate
    Dim Low                 As Double          'Bisection lower bound
    Dim High                As Double          'Bisection upper bound
    Dim HasHigh             As Boolean         'TRUE once an upper bound is known
    Dim Value               As Double          'P or Q at the iterate
    Dim Residual            As Double          'Signed distance to the target
    Dim Density             As Double          'Gamma density at the iterate
    Dim LogDensity          As Double          'Stable log-density for the Newton step
    Dim Z                   As Double          'Normal seed
    Dim T                   As Double          'Wilson-Hilferty working value
    Dim Converged           As Boolean         'TRUE once the iterate has settled
    Dim IterIdx             As Long            'Iteration index

'------------------------------------------------------------------------------
' HANDLE BOUNDARIES
'------------------------------------------------------------------------------
    'Return the lower boundary exactly
        If Probability <= 0# Then
            Result = 0#
            PROB_TryGammaInvP = True
            Exit Function
        End If

    'Refuse the degenerate upper boundary
        If ComplementProbability <= 0# Then
            FailMsg = "Gamma quantile is unbounded at Probability = 1"
            Exit Function
        End If

'------------------------------------------------------------------------------
' ORIENT ONTO THE SMALLER TAIL
'------------------------------------------------------------------------------
    'Match P below the median and Q above it
        If Probability <= ComplementProbability Then
            SolveLower = True
            Target = Probability
        Else
            SolveLower = False
            Target = ComplementProbability
        End If

'------------------------------------------------------------------------------
' SEED
'------------------------------------------------------------------------------
    'Wilson-Hilferty: X ~ A * (1 - 1/(9A) + Z/Sqr(9A))^3
        If Probability <= 0.5 Then
            Z = PROB_NormalInvCDFRaw(Probability)
        Else
            Z = -PROB_NormalInvCDFRaw(ComplementProbability)
        End If

        T = 1# - 1# / (9# * A) + Z / Sqr(9# * A)
        X = A * T * T * T

    'Fall back to the leading series term for small shape or a nonsense seed
        If A < 1# Or X <= 0# Or Not PROB_IsFinite(X) Then
            If SolveLower Then
                If Not PROB_TryExp((Log(Probability) + PROB_LogGamma(A + 1#)) / A, X) Then X = A
            Else
                X = A
            End If
        End If

    'Force a strictly positive seed
        If X <= 0# Or Not PROB_IsFinite(X) Then X = 0.00000001

'------------------------------------------------------------------------------
' SAFEGUARDED NEWTON
'------------------------------------------------------------------------------
    'Initialize the bracket; the upper bound is discovered by expansion
        Low = 0#
        High = 0#
        HasHigh = False

    'Iterate
        For IterIdx = 1 To PROB_INV_MAX_ITER
            'Evaluate the objective, always increasing in X
            'From PROB_GAMMAINV_FAST_MIN_SHAPE the routed tails serve. Below it
            'the quantile amplifies the tail's error by about 1 / A, so the
            'double-double entry points keep the inverse within its guarantee
                If SolveLower Then
                    If A >= PROB_GAMMAINV_FAST_MIN_SHAPE Then
                        If Not PROB_TryGammaRoutedP(A, X, Value, FailMsg) Then Exit Function
                    Else
                        If Not PROB_TryGammaRegularizedP(A, X, Value, FailMsg) Then Exit Function
                    End If
                    Residual = Value - Target
                Else
                    If A >= PROB_GAMMAINV_FAST_MIN_SHAPE Then
                        If Not PROB_TryGammaRoutedQ(A, X, Value, FailMsg) Then Exit Function
                    Else
                        If Not PROB_TryGammaRegularizedQ(A, X, Value, FailMsg) Then Exit Function
                    End If
                    Residual = Target - Value
                End If

            'Tighten the bracket
                If Residual < 0# Then
                    If X > Low Then Low = X
                Else
                    If (Not HasHigh) Or X < High Then High = X
                    HasHigh = True
                End If

            'Evaluate the gamma density, the derivative of the objective
                'Cancellation-free density (CR-P1-02); a failure leaves Density
                'at zero, which routes the step to the bisection fallback below.
                If Not PROB_TryGammaLogPdf(X, A, Log(X), 0#, LogDensity, FailMsg) Then
                    Density = 0#
                ElseIf Not PROB_TryExp(LogDensity, Density) Then
                    Density = 0#
                End If

            'Take a Newton step, falling back to bisection or expansion
                If Density <= 0# Then
                    If HasHigh Then
                        XNew = 0.5 * (Low + High)
                    Else
                        XNew = 2# * X
                    End If
                Else
                    XNew = X - Residual / Density

                    If HasHigh Then
                        If XNew <= Low Or XNew >= High Then XNew = 0.5 * (Low + High)
                    ElseIf XNew <= Low Then
                        XNew = 2# * X
                    End If
                End If

            'Return on convergence, including the case where the iterate has
            'settled onto a single Double and can no longer move
                If Abs(XNew - X) <= PROB_EPS * Abs(XNew) Or XNew = X Then
                    X = XNew
                    Converged = True
                    Exit For
                End If

            'Advance
                X = XNew
        Next IterIdx

'------------------------------------------------------------------------------
' REPORT NON-CONVERGENCE
'------------------------------------------------------------------------------
    'Never return an unsettled iterate
        If Not Converged Then
            FailMsg = "Incomplete gamma inverse failed to converge in " & _
                      PROB_INV_MAX_ITER & " iterations for A = " & A
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Return the quantile
        Result = X
    'Return success
        PROB_TryGammaInvP = True
End Function

'==============================================================================
' STANDARD NORMAL UPPER TAIL
'==============================================================================

Public Function PROB_NormalUpperTail( _
    ByVal Z As Double) _
    As Double
'
'==============================================================================
' PROB_NormalUpperTail
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Q(Z) = P(N(0,1) > Z) for Z >= 0 without subtracting from one, to
'   full relative precision wherever Q(Z) is a normal Double.
'
' WHY THIS EXISTS
'   The normal family's previous kernel combined a Hart rational approximation
'   below Z = 7.07 with a sixteen-level continued fraction above it. It was
'   accurate in absolute terms only, and its exponential factor rounded Z ^ 2
'   first (#72). The Student-t large-df route (#34) needs the same tail to full
'   relative precision, so the repaired kernel lives here, once, for both.
'
' METHOD
'   Q(Z) = E(Z) * F(Z), with E(Z) = Exp(-Z ^ 2 / 2) from PROB_ExpNegHalfSquare,
'   whose main argument is exact, and F(Z) = Q(Z) * Exp(Z ^ 2 / 2):
'
'     0 <= Z < 3      F is the rational P(Z) / D(Z), each evaluated by Horner
'                     in Z. Every coefficient but one is positive, so there is
'                     no cancellation to speak of.
'     3 <= Z < 38.5   F = (1 / Sqr(2 * Pi)) / d, where d is the Laplace
'                     continued fraction Z + 1/(Z + 2/(Z + 3/(Z + ...))),
'                     evaluated backwards over 60 levels.
'     Z >= 38.5       0: the one-sided tail rounds to zero in Double.
'
'   Every operation is written in the order the binary64 model in
'   benchmark/normal_tail_study evaluates it. Do not reassociate.
'
' ACCURACY
'   Not stated here. The binary64 model of this exact arithmetic, its
'   validation and holdout, and the predictions for every affected public
'   function are recorded in benchmark/normal_tail_study. Contracts are in
'   benchmark/accuracy_contracts.csv and change only with Excel evidence.
'
' PRECONDITION
'   Z >= 0. Callers reflect negative arguments.
'
' UPDATED
'   2026-10-13 - New (#72); replaces PROB_NormalUpperTailPositive in
'                M_STATS_PROBDIST_NORMALFAMILY.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Exponential         As Double          'Exp(-Z ^ 2 / 2), split exponent
    Dim SumP                As Double          'Rational numerator accumulator
    Dim SumD                As Double          'Rational denominator accumulator
    Dim Denominator         As Double          'Continued-fraction denominator
    Dim Level               As Long            'Continued-fraction level

'------------------------------------------------------------------------------
' HANDLE TRUE DOUBLE UNDERFLOW
'------------------------------------------------------------------------------
    'The one-sided tail rounds to zero at approximately Z = 38.49
        If Z >= PROB_NT_UNDERFLOW_Z Then
            PROB_NormalUpperTail = 0#
            Exit Function
        End If

'------------------------------------------------------------------------------
' CALCULATE COMMON EXPONENTIAL FACTOR
'------------------------------------------------------------------------------
    'The underflow cutoff above keeps Z inside the helper's precondition
        Exponential = PROB_ExpNegHalfSquare(Z)

'------------------------------------------------------------------------------
' CENTRAL REGION
'------------------------------------------------------------------------------
    'Rational approximation to Q(Z) * Exp(Z ^ 2 / 2) below the split
        If Z < PROB_NT_SPLIT Then
            SumP = PROB_NT_P7 * Z + PROB_NT_P6
            SumP = SumP * Z + PROB_NT_P5
            SumP = SumP * Z + PROB_NT_P4
            SumP = SumP * Z + PROB_NT_P3
            SumP = SumP * Z + PROB_NT_P2
            SumP = SumP * Z + PROB_NT_P1
            SumP = SumP * Z + PROB_NT_P0

            SumD = PROB_NT_D7 * Z + PROB_NT_D6
            SumD = SumD * Z + PROB_NT_D5
            SumD = SumD * Z + PROB_NT_D4
            SumD = SumD * Z + PROB_NT_D3
            SumD = SumD * Z + PROB_NT_D2
            SumD = SumD * Z + PROB_NT_D1
            SumD = SumD * Z + 1#

            PROB_NormalUpperTail = Exponential * (SumP / SumD)

'------------------------------------------------------------------------------
' TAIL
'------------------------------------------------------------------------------
        Else
        'Evaluate the Laplace continued fraction backwards, then scale by the
        'Mills ratio phi(Z) / Denominator
            Denominator = Z

            For Level = PROB_NT_CF_LEVELS To 1 Step -1
                Denominator = Z + CDbl(Level) / Denominator
            Next Level

            PROB_NormalUpperTail = _
                Exponential * (PROB_NT_INV_SQRT_TWO_PI / Denominator)
        End If
End Function

' BEGIN generated public Gamma integration
Private Function PROB_DD_SP_FromWords(ByVal HighWord As Long, ByVal LowWord As Long) As Double
'==============================================================================
' PURPOSE
'   PROB_DD_SP_FromWords: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Words As PROB_DD_Words, Number As PROB_DD_Number
    Words.High = HighWord
    Words.Low = LowWord
    LSet Number = Words
    PROB_DD_SP_FromWords = Number.Value
End Function

Private Function PROB_DD_SP_Negative(ByVal A As Double) As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_SP_Negative: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Number As PROB_DD_Number, Words As PROB_DD_Words
    Number.Value = A
    LSet Words = Number
    PROB_DD_SP_Negative = (Words.High < 0)
End Function

Private Function PROB_DD_SP_SignedZero(ByVal Negative As Boolean) As Double
'==============================================================================
' PURPOSE
'   PROB_DD_SP_SignedZero: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    If Negative Then PROB_DD_SP_SignedZero = PROB_DD_SP_FromWords(&H80000000, 0)
End Function

Private Function PROB_DD_SP_Shift(ByVal X As Double, ByVal Exponent As Long) As Double
'==============================================================================
' PURPOSE
'   PROB_DD_SP_Shift: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim J As Long
    If Exponent < -1074 Or Exponent > 1024 Then Err.Raise 5
    If Exponent >= 0 Then
        For J = 1 To Exponent
            X = X * 2#
        Next J
    Else
        For J = 1 To -Exponent
            X = X * 0.5
        Next J
    End If
    PROB_DD_SP_Shift = X
End Function

Private Sub PROB_DD_SP_Frexp(ByVal X As Double, ByRef Mantissa As Double, ByRef Exponent As Long)
'==============================================================================
' PURPOSE
'   PROB_DD_SP_Frexp: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Exponent = 0
    Mantissa = X
    If X = 0# Then Exit Sub
    Do While Abs(Mantissa) >= 1#
        Mantissa = Mantissa * 0.5
        Exponent = Exponent + 1
    Loop
    Do While Abs(Mantissa) < 0.5
        Mantissa = Mantissa * 2#
        Exponent = Exponent - 1
    Loop
End Sub

Private Function PROB_DD_SP_TwoSum(ByVal A As Double, ByVal B As Double) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SP_TwoSum: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim S As Double, V As Double, AV As Double, AR As Double, BR As Double
    S = A + B
    V = S - A
    AV = S - V
    AR = A - AV
    BR = B - V
    PROB_DD_SP_TwoSum = Array(S, AR + BR)
End Function

Private Function PROB_DD_SP_Product(ByVal A As Double, ByVal B As Double, _
    ByRef H As Double, ByRef L As Double, ByRef Exponent As Long) As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_SP_Product: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim AM As Double, BM As Double, AE As Long, BE As Long, Shift As Long
    Dim CA As Double, CB As Double, AH As Double, BH As Double
    Dim AL As Double, BL As Double, P As Double, E As Double, T As Double
    On Error GoTo Err_Handler
    H = 0#: L = 0#: Exponent = 0
    If Not PROB_IsFinite(A) Then Exit Function
    If Not PROB_IsFinite(B) Then Exit Function
    If A = 0# Or B = 0# Then
        H = PROB_DD_SP_SignedZero(PROB_DD_SP_Negative(A) Xor PROB_DD_SP_Negative(B))
        PROB_DD_SP_Product = True
        Exit Function
    End If
    PROB_DD_SP_Frexp A, AM, AE
    PROB_DD_SP_Frexp B, BM, BE
    P = AM * BM
    CA = 134217729# * AM
    CB = 134217729# * BM
    T = CA - AM
    AH = CA - T
    T = CB - BM
    BH = CB - T
    AL = AM - AH
    BL = BM - BH
    T = AH * BH
    E = T - P
    T = AH * BL
    E = E + T
    T = AL * BH
    E = E + T
    T = AL * BL
    E = E + T
    PROB_DD_SP_Frexp P, H, Shift
    L = PROB_DD_SP_Shift(E, -Shift)
    Exponent = AE + BE + Shift
    PROB_DD_SP_Product = True
    Exit Function
Err_Handler:
    H = 0#: L = 0#: Exponent = 0
    PROB_DD_SP_Product = False
End Function

Private Function PROB_DD_SGD_Try(ByVal Operation As Long, _
    ByVal AH As Double, ByVal AL As Double, ByVal AE As Long, _
    ByVal BH As Double, ByVal BL As Double, ByVal BE As Long, _
    ByRef H As Double, ByRef L As Double, ByRef E As Long, Optional ByRef Diagnostic As String = "") As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_SGD_Try: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Pair As Variant, Gap As Long, Shift As Long, Factor As Double
    Dim T As Double, TE As Long, RawH As Double, RawL As Double
    On Error GoTo Err_Handler
    H = 0#: L = 0#: E = 0
    If Not PROB_DD_SGD_Valid(AH, AL, AE) Then
        Diagnostic = "input A H=" & PROB_DD_SG_Bits(AH) & " L=" & PROB_DD_SG_Bits(AL) & " sum=" & PROB_DD_SG_Bits(AH + AL)
        Exit Function
    End If
    If Not PROB_DD_SGD_Valid(BH, BL, BE) Then
        Diagnostic = "input B H=" & PROB_DD_SG_Bits(BH) & " L=" & PROB_DD_SG_Bits(BL) & " sum=" & PROB_DD_SG_Bits(BH + BL)
        Exit Function
    End If
    If Operation < 1 Or Operation > 4 Then Exit Function
    If Operation = 2 Then
        BH = -BH: BL = -BL
        Operation = 1
    End If
    If Operation = 1 Then
        If AH = 0# Then
            If BH = 0# Then
                H = PROB_DD_SP_SignedZero(PROB_DD_SP_Negative(AH) And PROB_DD_SP_Negative(BH))
            Else
                H = BH: L = BL: E = BE
            End If
            PROB_DD_SGD_Try = True
            Exit Function
        End If
        If BH = 0# Then
            H = AH: L = AL: E = AE
            PROB_DD_SGD_Try = True
            Exit Function
        End If
        If AE < BE Then
            T = AH: AH = BH: BH = T
            T = AL: AL = BL: BL = T
            TE = AE: AE = BE: BE = TE
        End If
        Gap = AE - BE
        If Gap > 120 Then
            H = AH: L = AL: E = AE
            PROB_DD_SGD_Try = True
            Exit Function
        End If
        'One multiplication rounds a tiny aligned low component only once.
        Factor = PROB_DD_SP_Shift(1#, -Gap)
        BH = BH * Factor
        BL = BL * Factor
        Pair = PROB_DD_PV2_Add(Array(AH, AL), Array(BH, BL))
        E = AE
    Else
        If Operation = 4 And BH = 0# Then Exit Function
        If AH = 0# Or BH = 0# Then
            H = PROB_DD_SP_SignedZero(PROB_DD_SP_Negative(AH) Xor PROB_DD_SP_Negative(BH))
            PROB_DD_SGD_Try = True
            Exit Function
        End If
        If Operation = 3 Then
            Pair = PROB_DD_PV2_Mul(Array(AH, AL), Array(BH, BL))
            E = AE + BE
        Else
            Pair = PROB_DD_PV2_Div(Array(AH, AL), Array(BH, BL))
            E = AE - BE
        End If
    End If
    Pair = PROB_DD_PV2_Sum(CDbl(Pair(0)), CDbl(Pair(1)))
    RawH = Pair(0): RawL = Pair(1)
    If RawH = 0# Then
        H = RawH: L = 0#: E = 0
    Else
        PROB_DD_SP_Frexp RawH, H, Shift
        'If RawH is subnormal, the nonoverlapping RawL must be zero.
        If RawL <> 0# Then
            Factor = PROB_DD_SP_Shift(1#, -Shift)
            L = RawL * Factor
        End If
        E = E + Shift
    End If
    PROB_DD_SGD_Canonicalize H, L, E
    If Not PROB_DD_SGD_Valid(H, L, E) Then
        Diagnostic = "output H=" & PROB_DD_SG_Bits(H) & " L=" & PROB_DD_SG_Bits(L) & " E=" & CStr(E) & " sum=" & PROB_DD_SG_Bits(H + L)
        GoTo Err_Handler
    End If
    PROB_DD_SGD_Try = True
    Exit Function
Err_Handler:
    If Len(Diagnostic) = 0 Then Diagnostic = "runtime " & Err.Description
    H = 0#: L = 0#: E = 0
    PROB_DD_SGD_Try = False
End Function

Private Function PROB_DD_SGD_Round(ByVal H As Double, ByVal L As Double, _
    ByVal Exponent As Long, ByRef Result As Double) As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_SGD_Round: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Units As Double, LowUnits As Double, Nearest As Double
    Dim SumValue As Double, R As Double, Residual As Double, SignValue As Double
    Dim Pair As Variant, Odd As Boolean
    On Error GoTo Err_Handler
    Result = 0#
    If Not PROB_IsFinite(H) Then Exit Function
    If Not PROB_IsFinite(L) Then Exit Function
    If H = 0# Then
        If L <> 0# Then Exit Function
        Result = H
        PROB_DD_SGD_Round = True
        Exit Function
    End If
    If Not PROB_DD_SGD_Valid(H, L, Exponent) Then Exit Function
    If Exponent > 1024 Then Exit Function
    If Exponent >= -1021 Then
        Result = PROB_DD_SP_Shift(H, Exponent)
        If Not PROB_IsFinite(Result) Then GoTo Err_Handler
        PROB_DD_SGD_Round = True
        Exit Function
    End If
    If Exponent < -1074 Then
        Result = PROB_DD_SP_SignedZero(H < 0#)
        PROB_DD_SGD_Round = True
        Exit Function
    End If
    SignValue = 1#
    If H < 0# Then SignValue = -1#
    Units = PROB_DD_SP_Shift(Abs(H), Exponent + 1074)
    LowUnits = PROB_DD_SP_Shift(SignValue * L, Exponent + 1074)
    Nearest = VBA.Round(Units, 0)
    R = Units - Nearest
    Pair = PROB_DD_SP_TwoSum(R, LowUnits)
    R = Pair(0)
    Residual = Pair(1)
    'Nearest can exceed Long: parity is evaluated with exact Double arithmetic.
    Odd = (Nearest - 2# * Fix(Nearest * 0.5) <> 0#)
    If R > 0.5 Or (R = 0.5 And (Residual > 0# Or (Residual = 0# And Odd))) Then
        Nearest = Nearest + 1#
    ElseIf R < -0.5 Or (R = -0.5 And (Residual < 0# Or (Residual = 0# And Odd))) Then
        Nearest = Nearest - 1#
    End If
    If Nearest = 0# Then
        Result = PROB_DD_SP_SignedZero(H < 0#)
    Else
        Result = PROB_DD_SP_Shift(Nearest, -1074)
        Result = SignValue * Result
    End If
    PROB_DD_SGD_Round = True
    Exit Function
Err_Handler:
    Result = 0#
    PROB_DD_SGD_Round = False
End Function

Private Function PROB_DD_SGD_Half(ByVal H As Double, ByVal L As Double) As Double
'==============================================================================
' PURPOSE
'   PROB_DD_SGD_Half: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    If Abs(H) = 0.5 And ((H > 0# And L < 0#) Or (H < 0# And L > 0#)) Then
        PROB_DD_SGD_Half = PROB_DD_SP_FromWords(&H3C800000&, 0)
    Else
        PROB_DD_SGD_Half = PROB_DD_SP_FromWords(&H3C900000&, 0)
    End If
End Function

Private Function PROB_DD_SGD_Even(ByVal H As Double) As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_SGD_Even: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim N As PROB_DD_Number, W As PROB_DD_Words
    N.Value = H
    LSet W = N
    PROB_DD_SGD_Even = ((W.Low And 1&) = 0)
End Function

Private Function PROB_DD_SGD_Valid(ByVal H As Double, ByVal L As Double, ByVal E As Long) As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_SGD_Valid: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Half As Double
    If E < -32767 Or E > 32767 Then Exit Function
    If Not PROB_IsFinite(H) Or Not PROB_IsFinite(L) Then Exit Function
    If H = 0# Then
        PROB_DD_SGD_Valid = (L = 0# And E = 0)
        Exit Function
    End If
    If Abs(H) < 0.5 Or Abs(H) >= 1# Then Exit Function
    Half = PROB_DD_SGD_Half(H, L)
    PROB_DD_SGD_Valid = (Abs(L) < Half Or (Abs(L) = Half And PROB_DD_SGD_Even(H)))
End Function

Private Sub PROB_DD_SGD_Canonicalize(ByRef H As Double, ByRef L As Double, ByRef E As Long)
'==============================================================================
' PURPOSE
'   PROB_DD_SGD_Canonicalize: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Half As Double, N As PROB_DD_Number, W As PROB_DD_Words, OldH As Double, StepValue As Double
    Dim IncreaseMagnitude As Boolean
    If H = 0# Then Exit Sub
    Half = PROB_DD_SGD_Half(H, L)
    If Abs(L) < Half Or (Abs(L) = Half And PROB_DD_SGD_Even(H)) Then Exit Sub
    If Abs(L) > 2# * Half Then Err.Raise 5, "PROB_DD_SGD_Canonicalize", "residual exceeds repair range"
    OldH = H
    IncreaseMagnitude = ((H > 0# And L > 0#) Or (H < 0# And L < 0#))
    N.Value = H
    LSet W = N
    If IncreaseMagnitude Then
        If W.Low = -1 Then
            W.Low = 0: W.High = W.High + 1
        ElseIf W.Low = &H7FFFFFFF Then
            W.Low = &H80000000
        Else
            W.Low = W.Low + 1
        End If
    Else
        If W.Low = 0 Then
            W.Low = -1: W.High = W.High - 1
        ElseIf W.Low = &H80000000 Then
            W.Low = &H7FFFFFFF
        Else
            W.Low = W.Low - 1
        End If
    End If
    LSet N = W
    H = N.Value
    StepValue = H - OldH
    L = L - StepValue
    If Abs(H) >= 1# Then
        H = H * 0.5: L = L * 0.5: E = E + 1
    ElseIf Abs(H) < 0.5 Then
        H = H * 2#: L = L * 2#: E = E - 1
    End If
End Sub

Private Function PROB_DD_SG_Bits(ByVal X As Double) As String
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Bits: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim N As PROB_DD_Number, W As PROB_DD_Words
    N.Value = X
    LSet W = N
    PROB_DD_SG_Bits = Hex$(W.High) & ":" & Hex$(W.Low)
End Function

Private Function PROB_DD_SG_Coerce(ByVal V As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Coerce: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim H As Double, E As Long
    If IsArray(V) Then
        PROB_DD_SG_Coerce = V
    Else
        If Not PROB_IsFinite(CDbl(V)) Then Err.Raise 5
        PROB_DD_SP_Frexp CDbl(V), H, E
        PROB_DD_SG_Coerce = Array(H, 0#, E)
    End If
End Function

Private Function PROB_DD_SG_Op(ByVal Operation As Long, ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Op: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim U As Variant, V As Variant, H As Double, L As Double, E As Long, Fault As String
    U = PROB_DD_SG_Coerce(A): V = PROB_DD_SG_Coerce(B)
    If Not PROB_DD_SGD_Try(Operation, CDbl(U(0)), CDbl(U(1)), CLng(U(2)), _
        CDbl(V(0)), CDbl(V(1)), CLng(V(2)), H, L, E, Fault) Then
        Err.Raise 5, "PROB_DD_SG_Op", Fault & " operation " & CStr(Operation) & " A=" & CStr(U(0)) & ";" & CStr(U(1)) & ";" & CStr(U(2)) & _
            " B=" & CStr(V(0)) & ";" & CStr(V(1)) & ";" & CStr(V(2))
    End If
    PROB_DD_SG_Op = Array(H, L, E)
End Function

Private Function PROB_DD_SG_Add(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Add: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_SG_Add = PROB_DD_SG_Op(1, A, B)
End Function

Private Function PROB_DD_SG_Sub(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Sub: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_SG_Sub = PROB_DD_SG_Op(2, A, B)
End Function

Private Function PROB_DD_SG_Mul(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Mul: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_SG_Mul = PROB_DD_SG_Op(3, A, B)
End Function

Private Function PROB_DD_SG_Div(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Div: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_SG_Div = PROB_DD_SG_Op(4, A, B)
End Function

Private Function PROB_DD_SG_Neg(ByVal A As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Neg: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_SG_Neg = Array(-CDbl(A(0)), -CDbl(A(1)), CLng(A(2)))
End Function

Private Function PROB_DD_SG_Value(ByVal A As Variant) As Double
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Value: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Result As Double
    If Not PROB_DD_SGD_Round(CDbl(A(0)), CDbl(A(1)), CLng(A(2)), Result) Then Err.Raise 5, "PROB_DD_SG_Value", "rounding refused"
    PROB_DD_SG_Value = Result
End Function

Private Function PROB_DD_SG_Small(ByVal Term As Variant, ByVal Total As Variant) As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Small: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_SG_Small = (CDbl(Term(0)) = 0# Or _
        (CDbl(Total(0)) <> 0# And CLng(Term(2)) < CLng(Total(2)) - 108))
End Function

Private Function PROB_DD_SG_Ln2() As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Ln2: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_SG_Ln2 = Array(PROB_DD_SP_FromWords(&H3FE62E42&, &HFEFA39EF&), PROB_DD_SP_FromWords(&H3C7ABC9E&, &H3B39803F&), 0)
End Function

Private Function PROB_DD_SG_Log(ByVal X As Double) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Log: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim F As Double, E As Long, Z As Variant, Square As Variant
    Dim Term As Variant, Total As Variant, Delta As Variant, N As Long
    If Not PROB_IsFinite(X) Then Err.Raise 5
    If X <= 0# Then Err.Raise 5
    PROB_DD_SP_Frexp X, F, E
    Z = PROB_DD_SG_Div(PROB_DD_SG_Sub(F, 1#), PROB_DD_SG_Add(F, 1#))
    Square = PROB_DD_SG_Mul(Z, Z)
    Term = Z: Total = Z
    For N = 3 To 1000 Step 2
        Term = PROB_DD_SG_Mul(Term, Square)
        Delta = PROB_DD_SG_Div(Term, N)
        Total = PROB_DD_SG_Add(Total, Delta)
        If PROB_DD_SG_Small(Delta, Total) Then
            PROB_DD_SG_Log = PROB_DD_SG_Add(PROB_DD_SG_Mul(Total, 2#), PROB_DD_SG_Mul(PROB_DD_SG_Ln2(), E))
            Exit Function
        End If
    Next N
    Err.Raise 5
End Function

Private Function PROB_DD_SG_Exp(ByVal Z As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Exp: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Value As Double, N As Long, R As Variant, Term As Variant, Total As Variant, K As Long
    Value = PROB_DD_SG_Value(Z)
    If Value < -1500# Or Value > 8# Then Err.Raise 5
    N = CLng(Round(Value / PROB_DD_SP_FromWords(&H3FE62E42&, &HFEFA39EF&), 0))
    R = PROB_DD_SG_Sub(Z, PROB_DD_SG_Mul(PROB_DD_SG_Ln2(), N))
    Term = PROB_DD_SG_Coerce(1#): Total = Term
    For K = 1 To 1000
        Term = PROB_DD_SG_Div(PROB_DD_SG_Mul(Term, R), K)
        Total = PROB_DD_SG_Add(Total, Term)
        If PROB_DD_SG_Small(Term, Total) Then
            PROB_DD_SG_Exp = Array(CDbl(Total(0)), CDbl(Total(1)), CLng(Total(2)) + N)
            Exit Function
        End If
    Next K
    Err.Raise 5
End Function

Private Function PROB_DD_SG_Expm1(ByVal Z As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Expm1: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Term As Variant, Total As Variant, K As Long
    If Abs(PROB_DD_SG_Value(Z)) > 0.5 Then Err.Raise 5
    Term = Z: Total = Z
    For K = 2 To 1000
        Term = PROB_DD_SG_Div(PROB_DD_SG_Mul(Term, Z), K)
        Total = PROB_DD_SG_Add(Total, Term)
        If PROB_DD_SG_Small(Term, Total) Then
            PROB_DD_SG_Expm1 = Total
            Exit Function
        End If
    Next K
    Err.Raise 5
End Function

Private Function PROB_DD_SG_Log1p(ByVal Z As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_Log1p: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Value As Double, T As Variant, Square As Variant, Term As Variant
    Dim Total As Variant, Delta As Variant, K As Long
    Value = PROB_DD_SG_Value(Z)
    If Value < -0.8 Or Value > 0# Then Err.Raise 5
    T = PROB_DD_SG_Div(Z, PROB_DD_SG_Add(Z, 2#))
    Square = PROB_DD_SG_Mul(T, T)
    Term = T: Total = T
    For K = 3 To 2000 Step 2
        Term = PROB_DD_SG_Mul(Term, Square)
        Delta = PROB_DD_SG_Div(Term, K)
        Total = PROB_DD_SG_Add(Total, Delta)
        If PROB_DD_SG_Small(Delta, Total) Then
            PROB_DD_SG_Log1p = PROB_DD_SG_Mul(Total, 2#)
            Exit Function
        End If
    Next K
    Err.Raise 5
End Function

Private Function PROB_DD_SG_LogGamma(ByVal A As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_SG_LogGamma: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim U As Variant, V As Variant
    U = PROB_DD_SG_Sub(A, 0.5)
    V = Array(PROB_DD_SP_FromWords(&H3FE96E5E&, &H1B3C5AF7&), PROB_DD_SP_FromWords(&HBC880518&, &HFEB901F7&), -49)
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE35572&, &HAE72C2EE&), PROB_DD_SP_FromWords(&H3C826A5E&, &HAF086A60&), -48))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FED66F3&, &H18AE5EA7&), PROB_DD_SP_FromWords(&H3C7FDC39&, &HB2705763&), -48))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE65C75&, &HB71D73A7&), PROB_DD_SP_FromWords(&HBC7C4960&, &H0B916A88&), -47))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE10279&, &H2689D188&), PROB_DD_SP_FromWords(&H3C8720CC&, &H2B7BE6FB&), -46))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE9E20D&, &H2BB58450&), PROB_DD_SP_FromWords(&HBC7BD20C&, &H6A387A6E&), -46))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE3B25E&, &H708B456B&), PROB_DD_SP_FromWords(&H3C8D35FF&, &H74EE2CC0&), -45))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEDFC0C&, &H83BBF352&), PROB_DD_SP_FromWords(&HBC5D534E&, &H18864249&), -45))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE6D3F4&, &HCE91C72E&), PROB_DD_SP_FromWords(&HBC713AEB&, &H4D8F0CF8&), -44))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE16227&, &HE2371AE4&), PROB_DD_SP_FromWords(&HBC8DB3F1&, &H0D7CC516&), -43))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEA7B27&, &HAB6726A4&), PROB_DD_SP_FromWords(&HBC83770C&, &HA96E43B7&), -43))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE42CC5&, &HCCB85BA1&), PROB_DD_SP_FromWords(&HBC750D12&, &H4F368B45&), -42))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEEBFA5&, &H2AE009C6&), PROB_DD_SP_FromWords(&HBC50F730&, &H98D885B0&), -42))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE77025&, &HFFB629FC&), PROB_DD_SP_FromWords(&H3C7A8C91&, &HFBD4CC51&), -41))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE1DED2&, &HD825BB6F&), PROB_DD_SP_FromWords(&HBC7E343D&, &HD497F856&), -40))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEB4216&, &HA140F01E&), PROB_DD_SP_FromWords(&HBC8C6D43&, &HF025D8FC&), -40))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE4CB70&, &HD3097185&), PROB_DD_SP_FromWords(&H3C846D36&, &H7A4A7A07&), -39))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEFBCAF&, &H3A802F65&), PROB_DD_SP_FromWords(&HBC71601D&, &H7CA4BACB&), -39))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE839E0&, &HDACB4830&), PROB_DD_SP_FromWords(&H3C62D497&, &HE7B31E9A&), -38))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE27FA0&, &H40C5DA37&), PROB_DD_SP_FromWords(&HBC8B28EB&, &H572E2B88&), -37))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEC426C&, &HA67FEF49&), PROB_DD_SP_FromWords(&H3C822C46&, &H74A1157A&), -37))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE597BF&, &HC48AC196&), PROB_DD_SP_FromWords(&H3C8BAEE5&, &HC54842E9&), -36))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE08130&, &H11D7D91A&), PROB_DD_SP_FromWords(&HBC8D550A&, &HF0099556&), -35))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE93D7E&, &HA20F6C7F&), PROB_DD_SP_FromWords(&HBC812DE8&, &HCBCD3D82&), -35))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE34E99&, &HD340CA87&), PROB_DD_SP_FromWords(&HBC8416AF&, &H310C8312&), -34))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFED8C80&, &H723BC225&), PROB_DD_SP_FromWords(&HBC8E0DF9&, &H422BE676&), -34))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE69F02&, &HF35C279F&), PROB_DD_SP_FromWords(&HBC8DBF3F&, &H0099800A&), -33))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE15338&, &HD62BEBF4&), PROB_DD_SP_FromWords(&HBC8451AE&, &H0489B4E2&), -32))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEA8CBF&, &H58F242AB&), PROB_DD_SP_FromWords(&HBC747A52&, &HCD3A6641&), -32))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE45A45&, &H41411B2D&), PROB_DD_SP_FromWords(&H3C809250&, &H85654C7D&), -31))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEF381E&, &H2C0150C7&), PROB_DD_SP_FromWords(&H3C8403A5&, &H76642969&), -31))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE7F4C1&, &H8C998D6B&), PROB_DD_SP_FromWords(&H3C16A630&, &HA93DF275&), -30))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE2647E&, &HB6C95516&), PROB_DD_SP_FromWords(&HBC8ADEDC&, &HBF885061&), -29))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEC4210&, &H32D6F34B&), PROB_DD_SP_FromWords(&H3C8704DC&, &HFCDFA893&), -29))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE5B86D&, &HB198417B&), PROB_DD_SP_FromWords(&H3C7E2380&, &H4C8C8260&), -28))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE0B4A4&, &H4934AF42&), PROB_DD_SP_FromWords(&HBC85F670&, &H3DFCD0A8&), -27))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE9B6CA&, &H551B03C7&), PROB_DD_SP_FromWords(&H3C759D8F&, &H95F83956&), -27))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE3CDBA&, &H9595A081&), PROB_DD_SP_FromWords(&H3C8E2DB5&, &H54614458&), -26))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEE8689&, &H4A5D3179&), PROB_DD_SP_FromWords(&HBC096647&, &H8B98A9FE&), -26))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE78B4D&, &HBB5132FE&), PROB_DD_SP_FromWords(&H3C71A3B4&, &HA3DE5DB3&), -25))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE22C93&, &H4E31CF80&), PROB_DD_SP_FromWords(&HBC56E213&, &HE5457B50&), -24))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEC14F1&, &H98682057&), PROB_DD_SP_FromWords(&HBC5C1779&, &H819E660D&), -24))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE5B70D&, &H8C2D3282&), PROB_DD_SP_FromWords(&H3C741106&, &HA2C5BF7F&), -23))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE0CED7&, &HC5B04032&), PROB_DD_SP_FromWords(&HBC55C891&, &H4F796ECC&), -22))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEA0BDC&, &H123131CA&), PROB_DD_SP_FromWords(&HBC730167&, &H4563F2DA&), -22))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE43410&, &H29DBA039&), PROB_DD_SP_FromWords(&HBC535ECE&, &H10F3741A&), -21))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEF610E&, &H9965B00C&), PROB_DD_SP_FromWords(&HBC7EFCD8&, &H596275EC&), -21))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE8662D&, &HE65ECA58&), PROB_DD_SP_FromWords(&H3C68815F&, &HE55CE225&), -20))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE2FF5A&, &H00ECFEF1&), PROB_DD_SP_FromWords(&H3C69D037&, &H362FA1FF&), -19))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEDA062&, &HB3773FE2&), PROB_DD_SP_FromWords(&HBC8405C6&, &H0165D191&), -19))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE72340&, &H755AF21F&), PROB_DD_SP_FromWords(&H3C66DDFF&, &HF394B316&), -18))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE219DC&, &HEA3F7CEE&), PROB_DD_SP_FromWords(&H3C86E68A&, &HB8EDD7FC&), -17))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEC5FD3&, &H12A5D28A&), PROB_DD_SP_FromWords(&HBC8E392F&, &H1C7FA64A&), -17))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE648D2&, &H1536C0B3&), PROB_DD_SP_FromWords(&H3C88C931&, &HEEBB3135&), -16))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE18A72&, &HD2D506DD&), PROB_DD_SP_FromWords(&HBC8B73BB&, &HC28C2A0D&), -15))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEBAE9D&, &H8AB69059&), PROB_DD_SP_FromWords(&HBC83EB8A&, &H48F2B0AA&), -15))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE5E735&, &H99737474&), PROB_DD_SP_FromWords(&HBC7A754B&, &H20F04961&), -14))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE1623A&, &H15904D43&), PROB_DD_SP_FromWords(&H3C86D799&, &H89C80AEC&), -13))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEBB048&, &H486FE2BA&), PROB_DD_SP_FromWords(&H3C81CC08&, &H9C09215D&), -13))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE62327&, &H34DCCB6A&), PROB_DD_SP_FromWords(&HBC6B6203&, &H0AECE0A0&), -12))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE1C746&, &H45C54A48&), PROB_DD_SP_FromWords(&HBC62A4CE&, &H93235B7C&), -11))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFECB456&, &HB864572F&), PROB_DD_SP_FromWords(&HBC879CE2&, &HBFA33CA4&), -11))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE750AE&, &H6A104859&), PROB_DD_SP_FromWords(&HBC87737F&, &HB30C7F3C&), -10))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE313E8&, &H85750BAC&), PROB_DD_SP_FromWords(&H3C716907&, &HB67084CE&), -9))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEF814B&, &H7BDFBBCC&), PROB_DD_SP_FromWords(&HBC57AB64&, &H7A72E512&), -9))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFEA5035&, &H23A4E3E4&), PROB_DD_SP_FromWords(&H3C8630EE&, &H57ED3E2C&), -8))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE64F06&, &H652465F7&), PROB_DD_SP_FromWords(&H3C8CAC2D&, &H53771289&), -7))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE34DBD&, &HA148F3D6&), PROB_DD_SP_FromWords(&H3C89911A&, &H6BE1F65D&), -6))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE13342&, &H35278FAD&), PROB_DD_SP_FromWords(&H3C8D9D86&, &H2155642B&), -5))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE007AA&, &H83CEE1DF&), PROB_DD_SP_FromWords(&H3C7125D1&, &HC90250D0&), -4))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FE01AF6&, &H2A2929E8&), PROB_DD_SP_FromWords(&HBC84F325&, &HBDDAFAE3&), -3))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&HBFE2AED0&, &H59BD608A&), PROB_DD_SP_FromWords(&HBC4CD3D2&, &HCA77B63A&), -2))
    V = PROB_DD_SG_Add(PROB_DD_SG_Mul(V, U), Array(PROB_DD_SP_FromWords(&H3FEEEB95&, &HB094C191&), PROB_DD_SP_FromWords(&H3C834686&, &H3F58B075&), -1))
    PROB_DD_SG_LogGamma = PROB_DD_SG_Mul(PROB_DD_SG_Mul(A, PROB_DD_SG_Sub(A, 1#)), V)
End Function

Private Function PROB_DD_WG_Stirling(ByVal A As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_WG_Stirling: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Numerators As Variant, Denominators As Variant, Inverse As Variant, Square As Variant, Term As Variant
    Dim K As Long
    Numerators = Array(1#, -1#, 1#, -1#, 1#, -691#, 1#, -3617#, 43867#, -174611#)
    Denominators = Array(12#, 360#, 1260#, 1680#, 1188#, 360360#, 156#, 122400#, 244188#, 125400#)
    Inverse = PROB_DD_SG_Div(1#, A): Square = PROB_DD_SG_Mul(Inverse, Inverse)
    Term = PROB_DD_SG_Div(Numerators(9), Denominators(9))
    For K = 8 To 0 Step -1
        Term = PROB_DD_SG_Add(PROB_DD_SG_Mul(Term, Square), PROB_DD_SG_Div(Numerators(K), Denominators(K)))
    Next K
    PROB_DD_WG_Stirling = PROB_DD_SG_Mul(Term, Inverse)
End Function

Private Function PROB_DD_WG_Deviance(ByVal A As Double, ByVal X As Double) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_WG_Deviance: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim AA As Variant, XX As Variant, U As Variant, Term As Variant, Total As Variant, Delta As Variant, Value As Variant
    Dim N As Long, Converged As Boolean
    AA = PROB_DD_SG_Coerce(A): XX = PROB_DD_SG_Coerce(X)
    U = PROB_DD_SG_Div(PROB_DD_SG_Sub(XX, AA), AA)
    If Abs(PROB_DD_SG_Value(U)) <= 0.5 Then
        Term = PROB_DD_SG_Mul(U, U): Total = PROB_DD_SG_Div(Term, 2#)
        For N = 3 To 1000
            Term = PROB_DD_SG_Mul(Term, PROB_DD_SG_Neg(U))
            Delta = PROB_DD_SG_Div(Term, N)
            Total = PROB_DD_SG_Add(Total, Delta)
            If PROB_DD_SG_Small(Delta, Total) Then
                Value = PROB_DD_SG_Mul(AA, Total)
                Converged = True
                Exit For
            End If
        Next N
        If Not Converged Then Err.Raise 5, "PROB_DD_WG_Deviance", "series cap"
    Else
        Value = PROB_DD_SG_Sub(PROB_DD_SG_Sub(XX, AA), PROB_DD_SG_Mul(AA, PROB_DD_SG_Sub(PROB_DD_SG_Log(X), PROB_DD_SG_Log(A))))
    End If
    If CDbl(Value(0)) < 0# Then Err.Raise 5, "PROB_DD_WG_Deviance", "negative deviance"
    PROB_DD_WG_Deviance = Value
End Function

Private Sub PROB_DD_WG_Upper(ByVal A As Double, ByVal X As Double, ByVal LP As Variant, ByRef P As Double, ByRef Q As Double)
'==============================================================================
' PURPOSE
'   PROB_DD_WG_Upper: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim AA As Variant, XX As Variant, B As Variant, C As Variant, D As Variant, AN As Variant
    Dim Delta As Variant, Tail As Variant, H As Variant, QQ As Variant
    Dim N As Long, K As Long, Converged As Boolean
    AA = PROB_DD_SG_Coerce(A): XX = PROB_DD_SG_Coerce(X)
    B = PROB_DD_SG_Sub(PROB_DD_SG_Add(XX, 1#), AA)
    C = PROB_DD_SG_Coerce(1E+300): D = PROB_DD_SG_Div(1#, B)
    For N = 1 To 100000
        AN = PROB_DD_SG_Mul(-CDbl(N), PROB_DD_SG_Sub(N, AA))
        B = PROB_DD_SG_Add(B, 2#)
        D = PROB_DD_SG_Div(1#, PROB_DD_SG_Add(PROB_DD_SG_Mul(AN, D), B))
        C = PROB_DD_SG_Add(B, PROB_DD_SG_Div(AN, C))
        Delta = PROB_DD_SG_Sub(PROB_DD_SG_Mul(C, D), 1#)
        If CDbl(Delta(0)) = 0# Or CLng(Delta(2)) < -100 Then
            Converged = True
            Exit For
        End If
    Next N
    If Not Converged Then Err.Raise 5, "PROB_DD_WG_Upper", "continued fraction cap 100000"
    Tail = PROB_DD_SG_Coerce(0#)
    For K = N To 1 Step -1
        Tail = PROB_DD_SG_Div(PROB_DD_SG_Mul(-CDbl(K), PROB_DD_SG_Sub(K, AA)), _
            PROB_DD_SG_Add(PROB_DD_SG_Add(PROB_DD_SG_Sub(PROB_DD_SG_Add(XX, 1#), AA), 2# * K), Tail))
    Next K
    H = PROB_DD_SG_Div(1#, PROB_DD_SG_Add(PROB_DD_SG_Sub(PROB_DD_SG_Add(XX, 1#), AA), Tail))
    QQ = PROB_DD_SG_Mul(PROB_DD_SG_Mul(PROB_DD_SG_Exp(LP), AA), H)
    P = PROB_DD_SG_Value(PROB_DD_SG_Sub(1#, QQ)): Q = PROB_DD_SG_Value(QQ)
End Sub

Private Function PROB_DD_WG_Pair(ByVal A As Double, ByVal X As Double, ByRef P As Double, ByRef Q As Double, _
    Optional ByRef Diagnostic As String = "") As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_WG_Pair: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim AA As Variant, XX As Variant, Dev As Variant, LP As Variant, Constant As Variant
    Dim Term As Variant, Total As Variant, Ratio As Variant, Gap As Variant, Remainder As Variant, Guarded As Variant
    Dim PP As Variant, QQ As Variant, N As Long, Converged As Boolean, Underflow As Boolean, Stage As String
    On Error GoTo Err_Handler
    P = 0#: Q = 0#: Diagnostic = "": Stage = "inputs"
    If Not PROB_IsFinite(A) Then Exit Function
    If Not PROB_IsFinite(X) Then Exit Function
    If A <= 0# Or X < 0# Then Exit Function
    If X = 0# Then
        Q = 1#: PROB_DD_WG_Pair = True
        Exit Function
    End If
    If A <= 128# And X <= 1024# Then
        PROB_DD_WG_Pair = PROB_DD_EG_Pair(A, X, P, Q, Diagnostic)
        Exit Function
    End If
    AA = PROB_DD_SG_Coerce(A): XX = PROB_DD_SG_Coerce(X)
    If A <= 128# Then
        If X >= 1280# Then
            P = 1#: PROB_DD_WG_Pair = True
            Exit Function
        End If
        Stage = "small-shape upper"
        LP = PROB_DD_SG_Sub(PROB_DD_SG_Sub(PROB_DD_SG_Mul(PROB_DD_SG_Log(X), AA), PROB_DD_EG_LogGamma(AA)), XX)
        PROB_DD_WG_Upper A, X, LP, P, Q
        PROB_DD_WG_Pair = True
        Exit Function
    End If
    Stage = "deviance"
    Dev = PROB_DD_WG_Deviance(A, X)
    Underflow = (CLng(Dev(2)) >= 11)
    If Not Underflow Then Underflow = (PROB_DD_SG_Value(Dev) > 750#)
    If Underflow Then
        If X < A Then Q = 1# Else P = 1#
        PROB_DD_WG_Pair = True
        Exit Function
    End If
    Constant = PROB_DD_SG_Add(PROB_DD_SP_FromWords(&H3FED67F1&, &HC864BEB5&), PROB_DD_SP_FromWords(&HBC865B5A&, &H1B7FF5DF&))
    LP = PROB_DD_SG_Sub(PROB_DD_SG_Sub(PROB_DD_SG_Sub(PROB_DD_SG_Neg(Dev), PROB_DD_SG_Mul(PROB_DD_SG_Log(A), 0.5)), Constant), PROB_DD_WG_Stirling(AA))
    If X >= A + 1# Then
        Stage = "upper"
        PROB_DD_WG_Upper A, X, LP, P, Q
        PROB_DD_WG_Pair = True
        Exit Function
    End If
    Stage = "lower geometric remainder"
    Term = PROB_DD_SG_Coerce(1#): Total = Term
    For N = 1 To 100000
        Term = PROB_DD_SG_Div(PROB_DD_SG_Mul(Term, XX), PROB_DD_SG_Add(AA, N))
        Total = PROB_DD_SG_Add(Total, Term)
        Ratio = PROB_DD_SG_Div(XX, PROB_DD_SG_Add(PROB_DD_SG_Add(AA, N), 1#))
        Gap = PROB_DD_SG_Sub(1#, Ratio)
        If CDbl(Gap(0)) > 0# Then
            Remainder = PROB_DD_SG_Div(PROB_DD_SG_Mul(Term, Ratio), Gap)
            Guarded = PROB_DD_SG_Mul(Remainder, 4#)
            If CDbl(Guarded(0)) = 0# Or CLng(Guarded(2)) < CLng(Total(2)) - 68 Then
                Converged = True
                Exit For
            End If
        End If
    Next N
    If Not Converged Then Err.Raise 5, "PROB_DD_WG_Pair", "lower series cap 100000"
    Stage = "lower exponential"
    PROB_DD_EG_LowerPair PROB_DD_SG_Add(LP, PROB_DD_EG_LogPair(Total)), PP, QQ
    P = PROB_DD_SG_Value(PP): Q = PROB_DD_SG_Value(QQ)
    PROB_DD_WG_Pair = True
    Exit Function
Err_Handler:
    'Error 5 is this kernel's own domain or cap signal; any other runtime error
    'is unexpected and propagates, so the public function reports #VALUE!.
    If Err.Number <> 5 Then Err.Raise Err.Number, Err.Source, Err.Description
    Diagnostic = Stage & ": " & Err.Source & ": " & Err.Description
    P = 0#: Q = 0#: PROB_DD_WG_Pair = False
End Function

Private Function PROB_DD_EG_LogPair(ByVal A As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_EG_LogPair: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim F As Variant, Z As Variant, Square As Variant, Term As Variant, Total As Variant, Delta As Variant
    Dim N As Long
    If CDbl(A(0)) <= 0# Then Err.Raise 5
    F = Array(CDbl(A(0)), CDbl(A(1)), 0&)
    Z = PROB_DD_SG_Div(PROB_DD_SG_Sub(F, 1#), PROB_DD_SG_Add(F, 1#))
    Square = PROB_DD_SG_Mul(Z, Z): Term = Z: Total = Z
    For N = 3 To 1000 Step 2
        Term = PROB_DD_SG_Mul(Term, Square)
        Delta = PROB_DD_SG_Div(Term, N)
        Total = PROB_DD_SG_Add(Total, Delta)
        If PROB_DD_SG_Small(Delta, Total) Then
            PROB_DD_EG_LogPair = PROB_DD_SG_Add(PROB_DD_SG_Mul(Total, 2#), PROB_DD_SG_Mul(PROB_DD_SG_Ln2(), CLng(A(2))))
            Exit Function
        End If
    Next N
    Err.Raise 5, "PROB_DD_EG_LogPair", "iteration cap"
End Function

Private Function PROB_DD_EG_LogGamma(ByVal A As Variant) As Variant
'==============================================================================
' PURPOSE
'   Reuse one successfully computed DD LogGamma tuple for an identical input.
' NOTES
'   Key uses both IEEE bit patterns and the integer exponent, not rounded A.
'   Scalar cached components are copied into a fresh array on every hit.
'   A failed miss leaves the previous successful entry intact.
' GENERATED
'   benchmark/gamma_cache_study/cache_vba.py (#307).
'==============================================================================
    Static Ready As Boolean, PreviousKey As String
    Static CachedH As Double, CachedL As Double, CachedE As Long
    Dim Key As String, Value As Variant
    Key = PROB_DD_SG_Bits(CDbl(A(0))) & PROB_DD_SG_Bits(CDbl(A(1))) & ":" & CStr(CLng(A(2)))
    If Ready Then
        If Key = PreviousKey Then
            PROB_DD_EG_LogGamma = Array(CachedH, CachedL, CachedE)
            Exit Function
        End If
    End If
    Value = PROB_DD_EG_LogGammaUncached(A)
    Ready = False
    CachedH = CDbl(Value(0)): CachedL = CDbl(Value(1)): CachedE = CLng(Value(2))
    PreviousKey = Key
    Ready = True
    PROB_DD_EG_LogGamma = Value
End Function

Private Function PROB_DD_EG_LogGammaUncached(ByVal A As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_EG_LogGammaUncached: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim N As Long, K As Long, B As Variant, LG As Variant
    If PROB_DD_SG_Value(A) > 1# Then N = CLng(Fix(PROB_DD_SG_Value(A)))
    B = PROB_DD_SG_Sub(A, N)
    LG = PROB_DD_SG_LogGamma(B)
    For K = 1 To N
        LG = PROB_DD_SG_Add(LG, PROB_DD_EG_LogPair(PROB_DD_SG_Add(B, K)))
    Next K
    PROB_DD_EG_LogGammaUncached = LG
End Function

Private Sub PROB_DD_EG_LowerPair(ByVal LP As Variant, ByRef PP As Variant, ByRef QQ As Variant)
'==============================================================================
' PURPOSE
'   PROB_DD_EG_LowerPair: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Value As Double, Z As Variant, Halvings As Long, K As Long
    Value = PROB_DD_SG_Value(LP)
    If CDbl(LP(0)) > 0# Then Err.Raise 5, "PROB_DD_EG_LowerPair", "positive log probability"
    If Value < -750# Then
        PP = PROB_DD_SG_Coerce(0#): QQ = PROB_DD_SG_Coerce(1#)
        Exit Sub
    End If
    Z = LP
    Do While PROB_DD_SG_Value(Z) < -0.5
        Z = PROB_DD_SG_Mul(Z, 0.5)
        Halvings = Halvings + 1
    Loop
    QQ = PROB_DD_SG_Neg(PROB_DD_SG_Expm1(Z))
    For K = 1 To Halvings
        QQ = PROB_DD_SG_Mul(QQ, PROB_DD_SG_Sub(2#, QQ))
    Next K
    If Value >= -0.5 Then
        PP = PROB_DD_SG_Sub(1#, QQ)
    Else
        PP = PROB_DD_SG_Exp(LP)
    End If
End Sub

Private Function PROB_DD_EG1_Pair(ByVal A As Double, ByVal X As Double, ByRef P As Double, ByRef Q As Double, _
    Optional ByRef Diagnostic As String = "") As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_EG1_Pair: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim AA As Variant, XX As Variant, LG As Variant, Term As Variant, Total As Variant
    Dim Delta As Variant, LP As Variant, PP As Variant, QQ As Variant
    Dim B As Variant, C As Variant, D As Variant, AN As Variant, Tail As Variant, H As Variant
    Dim N As Long, K As Long, Converged As Boolean, Stage As String
    On Error GoTo Err_Handler
    P = 0#: Q = 0#: Diagnostic = "": Stage = "inputs"
    If Not PROB_IsFinite(A) Then Exit Function
    If Not PROB_IsFinite(X) Then Exit Function
    If A <= 0# Or A > 128# Or X <= 0# Or X > 1024# Then Exit Function
    AA = PROB_DD_SG_Coerce(A): XX = PROB_DD_SG_Coerce(X)
    Stage = "loggamma"
    LG = PROB_DD_EG_LogGamma(AA)
    If X < A + 1# Then
        If A <= 1# Then
            Stage = "alternating lower series"
            Term = PROB_DD_SG_Neg(XX)
            Total = PROB_DD_SG_Div(Term, PROB_DD_SG_Add(AA, 1#))
            For N = 2 To 1000
                Term = PROB_DD_SG_Div(PROB_DD_SG_Mul(Term, PROB_DD_SG_Neg(XX)), N)
                Delta = PROB_DD_SG_Div(Term, PROB_DD_SG_Add(AA, N))
                Total = PROB_DD_SG_Add(Total, Delta)
                If PROB_DD_SG_Small(Delta, Total) Then
                    Converged = True
                    Exit For
                End If
            Next N
            If Not Converged Then Err.Raise 5
            LP = PROB_DD_SG_Add(PROB_DD_SG_Sub(PROB_DD_SG_Mul(PROB_DD_SG_Log(X), AA), LG), PROB_DD_SG_Log1p(PROB_DD_SG_Mul(Total, AA)))
        Else
            Stage = "positive lower series"
            Term = PROB_DD_SG_Coerce(1#): Total = Term
            For N = 1 To 10000
                Term = PROB_DD_SG_Div(PROB_DD_SG_Mul(Term, XX), PROB_DD_SG_Add(AA, N))
                Total = PROB_DD_SG_Add(Total, Term)
                If PROB_DD_SG_Small(Term, Total) Then
                    Converged = True
                    Exit For
                End If
            Next N
            If Not Converged Then Err.Raise 5
            LP = PROB_DD_SG_Add(PROB_DD_SG_Sub(PROB_DD_SG_Sub(PROB_DD_SG_Mul(PROB_DD_SG_Log(X), AA), XX), LG), PROB_DD_EG_LogPair(Total))
        End If
        Stage = "lower exponential"
        PROB_DD_EG_LowerPair LP, PP, QQ
    Else
        Stage = "upper forward"
        B = PROB_DD_SG_Sub(PROB_DD_SG_Add(XX, 1#), AA)
        C = PROB_DD_SG_Coerce(1E+300): D = PROB_DD_SG_Div(1#, B)
        For N = 1 To 100000
            AN = PROB_DD_SG_Mul(-CDbl(N), PROB_DD_SG_Sub(N, AA))
            B = PROB_DD_SG_Add(B, 2#)
            D = PROB_DD_SG_Div(1#, PROB_DD_SG_Add(PROB_DD_SG_Mul(AN, D), B))
            C = PROB_DD_SG_Add(B, PROB_DD_SG_Div(AN, C))
            Delta = PROB_DD_SG_Sub(PROB_DD_SG_Mul(C, D), 1#)
            If CDbl(Delta(0)) = 0# Or CLng(Delta(2)) < -100 Then
                Converged = True
                Exit For
            End If
        Next N
        If Not Converged Then Err.Raise 5
        Stage = "upper backward"
        Tail = PROB_DD_SG_Coerce(0#)
        For K = N To 1 Step -1
            Tail = PROB_DD_SG_Div(PROB_DD_SG_Mul(-CDbl(K), PROB_DD_SG_Sub(K, AA)), _
                PROB_DD_SG_Add(PROB_DD_SG_Add(PROB_DD_SG_Sub(PROB_DD_SG_Add(XX, 1#), AA), 2# * K), Tail))
        Next K
        H = PROB_DD_SG_Div(1#, PROB_DD_SG_Add(PROB_DD_SG_Sub(PROB_DD_SG_Add(XX, 1#), AA), Tail))
        Stage = "upper exponential"
        QQ = PROB_DD_SG_Mul(PROB_DD_SG_Mul(PROB_DD_SG_Exp(PROB_DD_SG_Sub(PROB_DD_SG_Sub(PROB_DD_SG_Mul(PROB_DD_SG_Log(X), AA), LG), XX)), AA), H)
        PP = PROB_DD_SG_Sub(1#, QQ)
    End If
    Stage = "final rounding"
    P = PROB_DD_SG_Value(PP): Q = PROB_DD_SG_Value(QQ)
    PROB_DD_EG1_Pair = True
    Exit Function
Err_Handler:
    'Error 5 is this kernel's own domain or cap signal; any other runtime error
    'is unexpected and propagates, so the public function reports #VALUE!.
    If Err.Number <> 5 Then Err.Raise Err.Number, Err.Source, Err.Description
    Diagnostic = Stage & ": " & Err.Source & ": " & Err.Description
    P = 0#: Q = 0#
    PROB_DD_EG1_Pair = False
End Function

Private Function PROB_DD_EG_Pair(ByVal A As Double, ByVal X As Double, ByRef P As Double, ByRef Q As Double, _
    Optional ByRef Diagnostic As String = "") As Boolean
'==============================================================================
' PURPOSE
'   PROB_DD_EG_Pair: Gamma exponent-separated arithmetic.
' NOTES
'   Explicit Double stores; Windows little-endian word fixtures.
'   Operation graph retained from frozen Excel port b8efaf3.
' ERROR POLICY
'   Try functions return False; test failures remain visible.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim H As Double, L As Double, E As Long
    On Error GoTo Err_Handler
    P = 0#: Q = 0#: Diagnostic = ""
    If Not PROB_IsFinite(A) Then Exit Function
    If Not PROB_IsFinite(X) Then Exit Function
    If A = 2# And X > 0# And X <= PROB_DD_SP_FromWords(&H1FF00000&, 0) Then
        If Not PROB_DD_SP_Product(X, X, H, L, E) Then Err.Raise 5
        E = E - 1
        PROB_DD_SGD_Canonicalize H, L, E
        If Not PROB_DD_SGD_Round(H, L, E, P) Then Err.Raise 5
        Q = 1#
        PROB_DD_EG_Pair = True
    Else
        PROB_DD_EG_Pair = PROB_DD_EG1_Pair(A, X, P, Q, Diagnostic)
    End If
    Exit Function
Err_Handler:
    'Error 5 is this kernel's own domain or cap signal; any other runtime error
    'is unexpected and propagates, so the public function reports #VALUE!.
    If Err.Number <> 5 Then Err.Raise Err.Number, Err.Source, Err.Description
    P = 0#: Q = 0#: Diagnostic = "shape-two subnormal: " & Err.Description
    PROB_DD_EG_Pair = False
End Function

Private Function PROB_DD_PV2_H(ByVal V As Variant) As Double
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_H: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    If IsArray(V) Then
        PROB_DD_PV2_H = CDbl(V(0))
    Else
        PROB_DD_PV2_H = CDbl(V)
    End If
End Function

Private Function PROB_DD_PV2_L(ByVal V As Variant) As Double
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_L: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    If IsArray(V) Then PROB_DD_PV2_L = CDbl(V(1))
End Function

Private Function PROB_DD_PV2_Sum(ByVal A As Double, ByVal B As Double) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_Sum: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim S As Double, V As Double, AV As Double, AR As Double, BR As Double
    S = A + B
    V = S - A
    AV = S - V
    AR = A - AV
    BR = B - V
    PROB_DD_PV2_Sum = Array(S, AR + BR)
End Function

Private Function PROB_DD_PV2_Add(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_Add: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim U As Variant, V As Variant, S As Double, E As Double, F As Double
    U = PROB_DD_PV2_Sum(PROB_DD_PV2_H(A), PROB_DD_PV2_H(B))
    V = PROB_DD_PV2_Sum(PROB_DD_PV2_L(A), PROB_DD_PV2_L(B))
    S = U(0)
    E = U(1)
    E = E + CDbl(V(0))
    F = V(1)
    U = PROB_DD_PV2_Sum(S, E)
    S = U(0)
    E = U(1)
    E = E + F
    PROB_DD_PV2_Add = PROB_DD_PV2_Sum(S, E)
End Function

Private Function PROB_DD_PV2_Neg(ByVal A As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_Neg: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_PV2_Neg = Array(-PROB_DD_PV2_H(A), -PROB_DD_PV2_L(A))
End Function

Private Function PROB_DD_PV2_Sub(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_Sub: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    PROB_DD_PV2_Sub = PROB_DD_PV2_Add(A, PROB_DD_PV2_Neg(B))
End Function

Private Function PROB_DD_PV2_Mul(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_Mul: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim AH As Double, AL As Double, BH As Double, BL As Double
    Dim CA As Double, CB As Double, HA As Double, HB As Double
    Dim LA As Double, LB As Double, P As Double, E As Double, T As Double
    AH = PROB_DD_PV2_H(A): AL = PROB_DD_PV2_L(A): BH = PROB_DD_PV2_H(B): BL = PROB_DD_PV2_L(B)
    P = AH * BH
    CA = 134217729# * AH
    CB = 134217729# * BH
    T = CA - AH
    HA = CA - T
    T = CB - BH
    HB = CB - T
    LA = AH - HA
    LB = BH - HB
    T = HA * HB
    E = T - P
    T = HA * LB
    E = E + T
    T = LA * HB
    E = E + T
    T = LA * LB
    E = E + T
    T = AH * BL
    E = E + T
    T = AL * BH
    E = E + T
    T = AL * BL
    E = E + T
    PROB_DD_PV2_Mul = PROB_DD_PV2_Sum(P, E)
End Function

Private Function PROB_DD_PV2_Div(ByVal A As Variant, ByVal B As Variant) As Variant
'==============================================================================
' PURPOSE
'   PROB_DD_PV2_Div: double-double arithmetic of the frozen Precision v2 model.
' NOTES
'   Explicit Double stores preserve the operation boundaries under test.
'   Production arithmetic core under PROB_DD_SGD_Try; not a public entry point.
' ERROR POLICY
'   Errors propagate to the calling Gamma kernel.
' UPDATED
'   2026-11-08
'==============================================================================
    Dim Q As Variant, R As Variant, T As Double, J As Long
    T = PROB_DD_PV2_H(A) / PROB_DD_PV2_H(B)
    Q = Array(T, 0#)
    For J = 1 To 2
        R = PROB_DD_PV2_Sub(A, PROB_DD_PV2_Mul(Q, B))
        T = PROB_DD_PV2_H(R) / PROB_DD_PV2_H(B)
        Q = PROB_DD_PV2_Add(Q, T)
    Next J
    PROB_DD_PV2_Div = Q
End Function

' END generated public Gamma integration

' BEGIN generated binary64 Gamma route (#307)
Private Function PROB_B64_Pow2(ByVal Biased As Long) As Double
'==============================================================================
' PROB_B64_Pow2
'------------------------------------------------------------------------------
' PURPOSE
'   2 ^ (Biased - 1023), exactly, for a biased exponent in 1 .. 2046.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    PROB_B64_Pow2 = PROB_DD_SP_FromWords(Biased * &H100000, 0)
End Function

Private Function PROB_B64_Field(ByVal Y As Double) As Long
'==============================================================================
' PROB_B64_Field
'------------------------------------------------------------------------------
' PURPOSE
'   The biased exponent field of a Double: 0 for zero or a subnormal.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim N As PROB_DD_Number, W As PROB_DD_Words
    N.Value = Y
    LSet W = N
    PROB_B64_Field = (W.High And &H7FF00000) \ &H100000
End Function

Private Sub PROB_B64_TwoSum(ByVal A As Double, ByVal B As Double, ByRef S As Double, ByRef E As Double)
'==============================================================================
' PROB_B64_TwoSum
'------------------------------------------------------------------------------
' PURPOSE
'   S + E = A + B exactly, S the rounded sum (Knuth).
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim BB As Double, T As Double, U As Double
    S = A + B
    BB = S - A
    T = S - BB
    T = A - T
    U = B - BB
    E = T + U
End Sub

Private Sub PROB_B64_FastTwoSum(ByVal A As Double, ByVal B As Double, ByRef S As Double, ByRef E As Double)
'==============================================================================
' PROB_B64_FastTwoSum
'------------------------------------------------------------------------------
' PURPOSE
'   S + E = A + B exactly for |A| >= |B| (Dekker).
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim T As Double
    S = A + B
    T = S - A
    E = B - T
End Sub

Private Sub PROB_B64_Split(ByVal A As Double, ByRef Hi As Double, ByRef Lo As Double)
'==============================================================================
' PROB_B64_Split
'------------------------------------------------------------------------------
' PURPOSE
'   Hi + Lo = A, each with at most 26 significant bits (Veltkamp).
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Const SPLITTER As Double = 134217729#
    Dim C As Double, T As Double
    C = SPLITTER * A
    T = C - A
    Hi = C - T
    Lo = A - Hi
End Sub

Private Sub PROB_B64_TwoProd(ByVal A As Double, ByVal B As Double, ByRef P As Double, ByRef E As Double)
'==============================================================================
' PROB_B64_TwoProd
'------------------------------------------------------------------------------
' PURPOSE
'   P + E = A * B exactly, P the rounded product (Dekker).
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim AH As Double, AL As Double, BH As Double, BL As Double, T As Double
    P = A * B
    PROB_B64_Split A, AH, AL
    PROB_B64_Split B, BH, BL
    E = AH * BH
    E = E - P
    T = AH * BL
    E = E + T
    T = AL * BH
    E = E + T
    T = AL * BL
    E = E + T
End Sub

Private Sub PROB_B64_PairAdd(ByVal AH As Double, ByVal AL As Double, ByVal BH As Double, ByVal BL As Double, _
    ByRef SH As Double, ByRef SL As Double)
'==============================================================================
' PROB_B64_PairAdd
'------------------------------------------------------------------------------
' PURPOSE
'   The sum of two unevaluated pairs, as a pair.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim S As Double, E As Double, T As Double
    PROB_B64_TwoSum AH, BH, S, E
    T = AL + BL
    E = E + T
    PROB_B64_FastTwoSum S, E, SH, SL
End Sub

Private Sub PROB_B64_PairMul(ByVal AH As Double, ByVal AL As Double, ByVal B As Double, _
    ByRef PH As Double, ByRef PL As Double)
'==============================================================================
' PROB_B64_PairMul
'------------------------------------------------------------------------------
' PURPOSE
'   The product of a pair and a Double, as a pair.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim P As Double, E As Double, T As Double
    PROB_B64_TwoProd AH, B, P, E
    T = AL * B
    E = E + T
    PROB_B64_FastTwoSum P, E, PH, PL
End Sub

Private Sub PROB_B64_PairDiv(ByVal AH As Double, ByVal AL As Double, ByVal B As Double, _
    ByRef QH As Double, ByRef QL As Double)
'==============================================================================
' PROB_B64_PairDiv
'------------------------------------------------------------------------------
' PURPOSE
'   The quotient of a pair by a Double, as a pair.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim Q As Double, P As Double, E As Double, R As Double
    Q = AH / B
    PROB_B64_TwoProd Q, B, P, E
    R = AH - P
    R = R - E
    R = R + AL
    R = R / B
    PROB_B64_FastTwoSum Q, R, QH, QL
End Sub

Private Sub PROB_B64_PairLog(ByVal YH As Double, ByVal YL As Double, ByRef LH As Double, ByRef LL As Double)
'==============================================================================
' PROB_B64_PairLog
'------------------------------------------------------------------------------
' PURPOSE
'   log(YH + YL) as a pair, for a positive pair whose high part is normal.
'   Y = M 2^E with 0.5 <= M < 1; C = K / 256 nearest to M; then
'   log Y = E log 2 + log C + log(1 + U), U = (M - C) / C, |U| <= 2^-8,
'   log(1 + U) = U - U^2 / 2 + U^3 S(U), S(U) = sum (-U)^J / (J + 3), J = 0 .. 7.
' NOTES
'   log(K / 256) and log 2 are exact pairs; the table loads on the first call.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Static TableHi(128 To 256) As Double, TableLo(128 To 256) As Double, S(0 To 7) As Double
    Static Ln2Hi As Double, Ln2Lo As Double, Ready As Boolean
    Dim Field As Long, E As Long, K As Long, J As Long
    Dim Scale2 As Double, M As Double, C As Double, VH As Double, VL As Double, WH As Double, WL As Double
    Dim UH As Double, UL As Double, SH As Double, SL As Double, T As Double, Poly As Double, Cube As Double
    Dim AH As Double, AL As Double, EH As Double, EL As Double, Sign As Double
    If Not Ready Then
        TableHi(128) = PROB_DD_SP_FromWords(&HBFE62E42&, &HFEFA39EF&)
        TableLo(128) = PROB_DD_SP_FromWords(&HBC7ABC9E&, &H3B39803F&)
        TableHi(129) = PROB_DD_SP_FromWords(&HBFE5EE82&, &HAA241920&)
        TableLo(129) = PROB_DD_SP_FromWords(&HBC71C066&, &HD235EE63&)
        TableHi(130) = PROB_DD_SP_FromWords(&HBFE5AF40&, &H5C3649E0&)
        TableLo(130) = PROB_DD_SP_FromWords(&H3C86714F&, &HBCD8135B&)
        TableHi(131) = PROB_DD_SP_FromWords(&HBFE5707A&, &H26BB8C66&)
        TableLo(131) = PROB_DD_SP_FromWords(&HBC880BFF&, &H3303DD48&)
        TableHi(132) = PROB_DD_SP_FromWords(&HBFE5322E&, &H26867857&)
        TableLo(132) = PROB_DD_SP_FromWords(&HBC7988BA&, &H4AEA614D&)
        TableHi(133) = PROB_DD_SP_FromWords(&HBFE4F45A&, &H835A4E19&)
        TableLo(133) = PROB_DD_SP_FromWords(&HBC7D7493&, &H62382A77&)
        TableHi(134) = PROB_DD_SP_FromWords(&HBFE4B6FD&, &H6F970C1F&)
        TableLo(134) = PROB_DD_SP_FromWords(&HBC8C457B&, &H531506F6&)
        TableHi(135) = PROB_DD_SP_FromWords(&HBFE47A15&, &H27E8A2D3&)
        TableLo(135) = PROB_DD_SP_FromWords(&HBC82541A&, &HCA7D5844&)
        TableHi(136) = PROB_DD_SP_FromWords(&HBFE43D9F&, &HF2F923C5&)
        TableLo(136) = PROB_DD_SP_FromWords(&H3C784F48&, &H1051F71A&)
        TableHi(137) = PROB_DD_SP_FromWords(&HBFE4019C&, &H2125CA93&)
        TableLo(137) = PROB_DD_SP_FromWords(&HBC686CF0&, &HF38B461A&)
        TableHi(138) = PROB_DD_SP_FromWords(&HBFE3C608&, &H0C36BFB5&)
        TableLo(138) = PROB_DD_SP_FromWords(&HBC719306&, &H03D87B6E&)
        TableHi(139) = PROB_DD_SP_FromWords(&HBFE38AE2&, &H171976E7&)
        TableLo(139) = PROB_DD_SP_FromWords(&HBC821512&, &HAA596EA3&)
        TableHi(140) = PROB_DD_SP_FromWords(&HBFE35028&, &HAD9D8C86&)
        TableLo(140) = PROB_DD_SP_FromWords(&H3C7F01AB&, &H6065515C&)
        TableHi(141) = PROB_DD_SP_FromWords(&HBFE315DA&, &H4434068B&)
        TableLo(141) = PROB_DD_SP_FromWords(&HBC66C3A5&, &HF12642C9&)
        TableHi(142) = PROB_DD_SP_FromWords(&HBFE2DBF5&, &H57B0DF43&)
        TableLo(142) = PROB_DD_SP_FromWords(&H3C7B941E&, &HE770436B&)
        TableHi(143) = PROB_DD_SP_FromWords(&HBFE2A278&, &H6D0EC107&)
        TableLo(143) = PROB_DD_SP_FromWords(&H3C76A0C3&, &H43BE95DC&)
        TableHi(144) = PROB_DD_SP_FromWords(&HBFE26962&, &H1134DB92&)
        TableLo(144) = PROB_DD_SP_FromWords(&HBC8E0EFA&, &HDD9DB02B&)
        TableHi(145) = PROB_DD_SP_FromWords(&HBFE230B0&, &HD8BEBC98&)
        TableLo(145) = PROB_DD_SP_FromWords(&H3C6FCC8D&, &HBCCC25CB&)
        TableHi(146) = PROB_DD_SP_FromWords(&HBFE1F863&, &H5FC61659&)
        TableLo(146) = PROB_DD_SP_FromWords(&H3C72164F&, &HF40E9817&)
        TableHi(147) = PROB_DD_SP_FromWords(&HBFE1C078&, &H49AE6007&)
        TableLo(147) = PROB_DD_SP_FromWords(&HBC759BDD&, &HAE1CCCE2&)
        TableHi(148) = PROB_DD_SP_FromWords(&HBFE188EE&, &H40F23CA6&)
        TableLo(148) = PROB_DD_SP_FromWords(&HBC889DF1&, &H568CA0B0&)
        TableHi(149) = PROB_DD_SP_FromWords(&HBFE151C3&, &HF6F29612&)
        TableLo(149) = PROB_DD_SP_FromWords(&HBC7342EB&, &H628DBA17&)
        TableHi(150) = PROB_DD_SP_FromWords(&HBFE11AF8&, &H23C75AA8&)
        TableLo(150) = PROB_DD_SP_FromWords(&H3C891EEE&, &H7772C7C2&)
        TableHi(151) = PROB_DD_SP_FromWords(&HBFE0E489&, &H8611CCE1&)
        TableLo(151) = PROB_DD_SP_FromWords(&HBC83300F&, &H002E836E&)
        TableHi(152) = PROB_DD_SP_FromWords(&HBFE0AE76&, &HE2D054FA&)
        TableLo(152) = PROB_DD_SP_FromWords(&HBC80D710&, &HFCFC4E0D&)
        TableHi(153) = PROB_DD_SP_FromWords(&HBFE078BF&, &H0533C568&)
        TableLo(153) = PROB_DD_SP_FromWords(&HBC62241E&, &HDF5FD1F7&)
        TableHi(154) = PROB_DD_SP_FromWords(&HBFE04360&, &HBE7603AD&)
        TableLo(154) = PROB_DD_SP_FromWords(&H3C617F9E&, &H54E78104&)
        TableHi(155) = PROB_DD_SP_FromWords(&HBFE00E5A&, &HE5B207AB&)
        TableLo(155) = PROB_DD_SP_FromWords(&HBC61713A&, &H36138E19&)
        TableHi(156) = PROB_DD_SP_FromWords(&HBFDFB358&, &HAF7A4884&)
        TableLo(156) = PROB_DD_SP_FromWords(&HBC67E8F0&, &H5924D259&)
        TableHi(157) = PROB_DD_SP_FromWords(&HBFDF4AA7&, &HEE03192D&)
        TableLo(157) = PROB_DD_SP_FromWords(&H3C60D487&, &HF5ABA5E5&)
        TableHi(158) = PROB_DD_SP_FromWords(&HBFDEE2A1&, &H56B413E5&)
        TableLo(158) = PROB_DD_SP_FromWords(&H3C174B71&, &HFB5E57E3&)
        TableHi(159) = PROB_DD_SP_FromWords(&HBFDE7B42&, &HC3DDAD73&)
        TableLo(159) = PROB_DD_SP_FromWords(&HBC757D64&, &H6A17BC6A&)
        TableHi(160) = PROB_DD_SP_FromWords(&HBFDE148A&, &H1A2726CE&)
        TableLo(160) = PROB_DD_SP_FromWords(&H3C7AC81C&, &HC8A4DFB8&)
        TableHi(161) = PROB_DD_SP_FromWords(&HBFDDAE75&, &H484C9616&)
        TableLo(161) = PROB_DD_SP_FromWords(&H3C70B583&, &H7185A661&)
        TableHi(162) = PROB_DD_SP_FromWords(&HBFDD4902&, &H46DEFA6B&)
        TableLo(162) = PROB_DD_SP_FromWords(&HBC7D7F4D&, &H3B3D406B&)
        TableHi(163) = PROB_DD_SP_FromWords(&HBFDCE42F&, &H18064743&)
        TableLo(163) = PROB_DD_SP_FromWords(&HBC707982&, &H70B29F39&)
        TableHi(164) = PROB_DD_SP_FromWords(&HBFDC7FF9&, &HC74554C9&)
        TableLo(164) = PROB_DD_SP_FromWords(&HBC6223EA&, &HDB651B4A&)
        TableHi(165) = PROB_DD_SP_FromWords(&HBFDC1C60&, &H693FA39E&)
        TableLo(165) = PROB_DD_SP_FromWords(&H3C7BFC00&, &HB8F3FEAA&)
        TableHi(166) = PROB_DD_SP_FromWords(&HBFDBB961&, &H1B80E2FB&)
        TableLo(166) = PROB_DD_SP_FromWords(&HBC46FD02&, &H999B21E1&)
        TableHi(167) = PROB_DD_SP_FromWords(&HBFDB56FA&, &H04462909&)
        TableLo(167) = PROB_DD_SP_FromWords(&HBC7494B6&, &H10665378&)
        TableHi(168) = PROB_DD_SP_FromWords(&HBFDAF529&, &H5248CDD0&)
        TableLo(168) = PROB_DD_SP_FromWords(&HBC79D56C&, &H45DD3E86&)
        TableHi(169) = PROB_DD_SP_FromWords(&HBFDA93ED&, &H3C8AD9E3&)
        TableLo(169) = PROB_DD_SP_FromWords(&HBC7BCAFA&, &H9DE97203&)
        TableHi(170) = PROB_DD_SP_FromWords(&HBFDA3344&, &H0224FA79&)
        TableLo(170) = PROB_DD_SP_FromWords(&H3C6BA806&, &H2860AE23&)
        TableHi(171) = PROB_DD_SP_FromWords(&HBFD9D32B&, &HEA15ED3B&)
        TableLo(171) = PROB_DD_SP_FromWords(&HBC487BCB&, &HCFD3E187&)
        TableHi(172) = PROB_DD_SP_FromWords(&HBFD973A3&, &H431356AE&)
        TableLo(172) = PROB_DD_SP_FromWords(&H3C689D28&, &H16CF838F&)
        TableHi(173) = PROB_DD_SP_FromWords(&HBFD914A8&, &H635BF68A&)
        TableLo(173) = PROB_DD_SP_FromWords(&H3C7AD4BB&, &H98C1F2C5&)
        TableHi(174) = PROB_DD_SP_FromWords(&HBFD8B639&, &HA88B2DF5&)
        TableLo(174) = PROB_DD_SP_FromWords(&H3C770F2F&, &H38238303&)
        TableHi(175) = PROB_DD_SP_FromWords(&HBFD85855&, &H776DCBFB&)
        TableLo(175) = PROB_DD_SP_FromWords(&H3C748666&, &H6443B153&)
        TableHi(176) = PROB_DD_SP_FromWords(&HBFD7FAFA&, &H3BD8151C&)
        TableLo(176) = PROB_DD_SP_FromWords(&H3C521902&, &H4ACD3B77&)
        TableHi(177) = PROB_DD_SP_FromWords(&HBFD79E26&, &H687CFB3E&)
        TableLo(177) = PROB_DD_SP_FromWords(&H3C7C1688&, &H17443F22&)
        TableHi(178) = PROB_DD_SP_FromWords(&HBFD741D8&, &H76C67BB1&)
        TableLo(178) = PROB_DD_SP_FromWords(&HBC784A4E&, &HE3059583&)
        TableHi(179) = PROB_DD_SP_FromWords(&HBFD6E60E&, &HE6AF1972&)
        TableLo(179) = PROB_DD_SP_FromWords(&HBC5657C2&, &H22D868CD&)
        TableHi(180) = PROB_DD_SP_FromWords(&HBFD68AC8&, &H3E9C6A14&)
        TableLo(180) = PROB_DD_SP_FromWords(&HBC5A64EA&, &HDD740178&)
        TableHi(181) = PROB_DD_SP_FromWords(&HBFD63003&, &H0B3AAC49&)
        TableLo(181) = PROB_DD_SP_FromWords(&HBC6DC18C&, &HE51FFF99&)
        TableHi(182) = PROB_DD_SP_FromWords(&HBFD5D5BD&, &HDF595F30&)
        TableLo(182) = PROB_DD_SP_FromWords(&H3C765411&, &H48CBB8A2&)
        TableHi(183) = PROB_DD_SP_FromWords(&HBFD57BF7&, &H53C8D1FB&)
        TableLo(183) = PROB_DD_SP_FromWords(&H3C60908D&, &H15F88B63&)
        TableHi(184) = PROB_DD_SP_FromWords(&HBFD522AE&, &H0738A3D8&)
        TableLo(184) = PROB_DD_SP_FromWords(&H3C68F7E9&, &HB38A6979&)
        TableHi(185) = PROB_DD_SP_FromWords(&HBFD4C9E0&, &H9E172C3C&)
        TableLo(185) = PROB_DD_SP_FromWords(&H3C512361&, &H5B147A5D&)
        TableHi(186) = PROB_DD_SP_FromWords(&HBFD4718D&, &HC271C41B&)
        TableLo(186) = PROB_DD_SP_FromWords(&HBC38FB4C&, &H14C56EEF&)
        TableHi(187) = PROB_DD_SP_FromWords(&HBFD419B4&, &H23D5E8C7&)
        TableLo(187) = PROB_DD_SP_FromWords(&HBC60DBB2&, &H43827392&)
        TableHi(188) = PROB_DD_SP_FromWords(&HBFD3C252&, &H77333184&)
        TableLo(188) = PROB_DD_SP_FromWords(&H3C72AD27&, &HE50A8EC6&)
        TableHi(189) = PROB_DD_SP_FromWords(&HBFD36B67&, &H76BE1117&)
        TableLo(189) = PROB_DD_SP_FromWords(&H3C5324F0&, &HE883858E&)
        TableHi(190) = PROB_DD_SP_FromWords(&HBFD314F1&, &HE1D35CE4&)
        TableLo(190) = PROB_DD_SP_FromWords(&H3C73D699&, &H09E5C3DC&)
        TableHi(191) = PROB_DD_SP_FromWords(&HBFD2BEF0&, &H7CDC9354&)
        TableLo(191) = PROB_DD_SP_FromWords(&H3C782DAD&, &H7FD86088&)
        TableHi(192) = PROB_DD_SP_FromWords(&HBFD26962&, &H1134DB92&)
        TableLo(192) = PROB_DD_SP_FromWords(&HBC7E0EFA&, &HDD9DB02B&)
        TableHi(193) = PROB_DD_SP_FromWords(&HBFD21445&, &H6D0EB8D4&)
        TableLo(193) = PROB_DD_SP_FromWords(&HBC6F7AE9&, &H1AEBA60A&)
        TableHi(194) = PROB_DD_SP_FromWords(&HBFD1BF99&, &H635A6B95&)
        TableLo(194) = PROB_DD_SP_FromWords(&H3C612AEB&, &H84249223&)
        TableHi(195) = PROB_DD_SP_FromWords(&HBFD16B5C&, &HCBACFB73&)
        TableLo(195) = PROB_DD_SP_FromWords(&HBC766FBD&, &H28B40935&)
        TableHi(196) = PROB_DD_SP_FromWords(&HBFD1178E&, &H8227E47C&)
        TableLo(196) = PROB_DD_SP_FromWords(&H3C60E63A&, &H5F01C691&)
        TableHi(197) = PROB_DD_SP_FromWords(&HBFD0C42D&, &H676162E3&)
        TableLo(197) = PROB_DD_SP_FromWords(&HBC5162C7&, &H9D5D11EE&)
        TableHi(198) = PROB_DD_SP_FromWords(&HBFD07138&, &H604D5862&)
        TableLo(198) = PROB_DD_SP_FromWords(&HBC7CDB16&, &HED4E9138&)
        TableHi(199) = PROB_DD_SP_FromWords(&HBFD01EAE&, &H5626C691&)
        TableLo(199) = PROB_DD_SP_FromWords(&H3C418290&, &HBD2932E2&)
        TableHi(200) = PROB_DD_SP_FromWords(&HBFCF991C&, &H6CB3B379&)
        TableLo(200) = PROB_DD_SP_FromWords(&HBC6F6650&, &H66F980A2&)
        TableHi(201) = PROB_DD_SP_FromWords(&HBFCEF5AD&, &HE4DCFFE6&)
        TableLo(201) = PROB_DD_SP_FromWords(&H3C508AB2&, &HDDC708A0&)
        TableHi(202) = PROB_DD_SP_FromWords(&HBFCE530E&, &HFFE71012&)
        TableLo(202) = PROB_DD_SP_FromWords(&HBC422760&, &H41F43042&)
        TableHi(203) = PROB_DD_SP_FromWords(&HBFCDB13D&, &HB0D48940&)
        TableLo(203) = PROB_DD_SP_FromWords(&HBC5AA11D&, &H49F96CB9&)
        TableHi(204) = PROB_DD_SP_FromWords(&HBFCD1037&, &HF2655E7B&)
        TableLo(204) = PROB_DD_SP_FromWords(&HBC660629&, &H242471A2&)
        TableHi(205) = PROB_DD_SP_FromWords(&HBFCC6FFB&, &HC6F00F71&)
        TableLo(205) = PROB_DD_SP_FromWords(&H3C68E58B&, &H2C57A4A5&)
        TableHi(206) = PROB_DD_SP_FromWords(&HBFCBD087&, &H383BD8AD&)
        TableLo(206) = PROB_DD_SP_FromWords(&HBC3DD355&, &HF6A516D7&)
        TableHi(207) = PROB_DD_SP_FromWords(&HBFCB31D8&, &H575BCE3D&)
        TableLo(207) = PROB_DD_SP_FromWords(&H3C66353A&, &HB386A94D&)
        TableHi(208) = PROB_DD_SP_FromWords(&HBFCA93ED&, &H3C8AD9E3&)
        TableLo(208) = PROB_DD_SP_FromWords(&HBC6BCAFA&, &H9DE97203&)
        TableHi(209) = PROB_DD_SP_FromWords(&HBFC9F6C4&, &H07089664&)
        TableLo(209) = PROB_DD_SP_FromWords(&HBC435A19&, &H605E67EF&)
        TableHi(210) = PROB_DD_SP_FromWords(&HBFC95A5A&, &HDCF7017F&)
        TableLo(210) = PROB_DD_SP_FromWords(&HBC5142C5&, &H07FB7A3D&)
        TableHi(211) = PROB_DD_SP_FromWords(&HBFC8BEAF&, &HEB38FE8C&)
        TableLo(211) = PROB_DD_SP_FromWords(&HBC555AA8&, &HB6997A40&)
        TableHi(212) = PROB_DD_SP_FromWords(&HBFC823C1&, &H6551A3C2&)
        TableLo(212) = PROB_DD_SP_FromWords(&H3C61232C&, &HE70BE781&)
        TableHi(213) = PROB_DD_SP_FromWords(&HBFC7898D&, &H85444C73&)
        TableLo(213) = PROB_DD_SP_FromWords(&HBC5EF8F6&, &HEBCFB201&)
        TableHi(214) = PROB_DD_SP_FromWords(&HBFC6F012&, &H8B756ABC&)
        TableLo(214) = PROB_DD_SP_FromWords(&H3C68DE59&, &HC21E166C&)
        TableHi(215) = PROB_DD_SP_FromWords(&HBFC6574E&, &HBE8C133A&)
        TableLo(215) = PROB_DD_SP_FromWords(&H3C3D34F0&, &HF4621BED&)
        TableHi(216) = PROB_DD_SP_FromWords(&HBFC5BF40&, &H6B543DB2&)
        TableLo(216) = PROB_DD_SP_FromWords(&H3C21F5B4&, &H4C0DF7E7&)
        TableHi(217) = PROB_DD_SP_FromWords(&HBFC527E5&, &HE4A1B58D&)
        TableLo(217) = PROB_DD_SP_FromWords(&H3C271A96&, &H82395BFD&)
        TableHi(218) = PROB_DD_SP_FromWords(&HBFC4913D&, &H8333B561&)
        TableLo(218) = PROB_DD_SP_FromWords(&H3C50D560&, &H4930F135&)
        TableHi(219) = PROB_DD_SP_FromWords(&HBFC3FB45&, &HA59928CC&)
        TableLo(219) = PROB_DD_SP_FromWords(&H3C6D87E6&, &HA354D056&)
        TableHi(220) = PROB_DD_SP_FromWords(&HBFC365FC&, &HB0159016&)
        TableLo(220) = PROB_DD_SP_FromWords(&HBC57D411&, &HA5B944AD&)
        TableHi(221) = PROB_DD_SP_FromWords(&HBFC2D161&, &H0C86813A&)
        TableLo(221) = PROB_DD_SP_FromWords(&H3C5499A3&, &HF25AF95F&)
        TableHi(222) = PROB_DD_SP_FromWords(&HBFC23D71&, &H2A49C202&)
        TableLo(222) = PROB_DD_SP_FromWords(&H3C66E381&, &H61051D69&)
        TableHi(223) = PROB_DD_SP_FromWords(&HBFC1AA2B&, &H7E23F72A&)
        TableLo(223) = PROB_DD_SP_FromWords(&H3C4C6EF1&, &HD9B2EF7E&)
        TableHi(224) = PROB_DD_SP_FromWords(&HBFC1178E&, &H8227E47C&)
        TableLo(224) = PROB_DD_SP_FromWords(&H3C50E63A&, &H5F01C691&)
        TableHi(225) = PROB_DD_SP_FromWords(&HBFC08598&, &HB59E3A07&)
        TableLo(225) = PROB_DD_SP_FromWords(&H3C6DD700&, &H9902BF32&)
        TableHi(226) = PROB_DD_SP_FromWords(&HBFBFE891&, &H39DBD566&)
        TableLo(226) = PROB_DD_SP_FromWords(&H3C5AC9F4&, &H215F9393&)
        TableHi(227) = PROB_DD_SP_FromWords(&HBFBEC739&, &H830A1120&)
        TableLo(227) = PROB_DD_SP_FromWords(&H3C4A2BF9&, &H91780D3F&)
        TableHi(228) = PROB_DD_SP_FromWords(&HBFBDA727&, &H638446A2&)
        TableLo(228) = PROB_DD_SP_FromWords(&HBC5401FA&, &H71733019&)
        TableHi(229) = PROB_DD_SP_FromWords(&HBFBC8858&, &H01BC4B23&)
        TableLo(229) = PROB_DD_SP_FromWords(&HBC5A38CB&, &H559A6706&)
        TableHi(230) = PROB_DD_SP_FromWords(&HBFBB6AC8&, &H8DAD5B1C&)
        TableLo(230) = PROB_DD_SP_FromWords(&H3C40057E&, &HED1CA59F&)
        TableHi(231) = PROB_DD_SP_FromWords(&HBFBA4E76&, &H40B1BC38&)
        TableLo(231) = PROB_DD_SP_FromWords(&H3C55B5CA&, &H203E4259&)
        TableHi(232) = PROB_DD_SP_FromWords(&HBFB9335E&, &H5D594989&)
        TableLo(232) = PROB_DD_SP_FromWords(&H3C5478A8&, &H5704CCB7&)
        TableHi(233) = PROB_DD_SP_FromWords(&HBFB8197E&, &H2F40E3F0&)
        TableLo(233) = PROB_DD_SP_FromWords(&HBC3B9F2D&, &HFFBEED43&)
        TableHi(234) = PROB_DD_SP_FromWords(&HBFB700D3&, &H0AEAC0E1&)
        TableLo(234) = PROB_DD_SP_FromWords(&H3C272566&, &H212CDD05&)
        TableHi(235) = PROB_DD_SP_FromWords(&HBFB5E95A&, &H4D9791CB&)
        TableLo(235) = PROB_DD_SP_FromWords(&HBC5F3874&, &H5C5C450A&)
        TableHi(236) = PROB_DD_SP_FromWords(&HBFB4D311&, &H5D207EAC&)
        TableLo(236) = PROB_DD_SP_FromWords(&HBC5769F4&, &H2C7842CC&)
        TableHi(237) = PROB_DD_SP_FromWords(&HBFB3BDF5&, &HA7D1EE64&)
        TableLo(237) = PROB_DD_SP_FromWords(&HBC47A976&, &HD3B5B45F&)
        TableHi(238) = PROB_DD_SP_FromWords(&HBFB2AA04&, &HA44717A5&)
        TableLo(238) = PROB_DD_SP_FromWords(&H3C5D15D3&, &H8D2FA3F7&)
        TableHi(239) = PROB_DD_SP_FromWords(&HBFB1973B&, &HD1465567&)
        TableLo(239) = PROB_DD_SP_FromWords(&H3C475583&, &H67A6ACF6&)
        TableHi(240) = PROB_DD_SP_FromWords(&HBFB08598&, &HB59E3A07&)
        TableLo(240) = PROB_DD_SP_FromWords(&H3C5DD700&, &H9902BF32&)
        TableHi(241) = PROB_DD_SP_FromWords(&HBFAEEA31&, &HC006B87C&)
        TableLo(241) = PROB_DD_SP_FromWords(&H3C43E4FC&, &H93B7B66C&)
        TableHi(242) = PROB_DD_SP_FromWords(&HBFACCB73&, &HCDDDB2CC&)
        TableLo(242) = PROB_DD_SP_FromWords(&H3C4E48FB&, &H0500EFD4&)
        TableHi(243) = PROB_DD_SP_FromWords(&HBFAAAEF2&, &HD0FB10FC&)
        TableLo(243) = PROB_DD_SP_FromWords(&HBC2A353B&, &HB42E0ADD&)
        TableHi(244) = PROB_DD_SP_FromWords(&HBFA894AA&, &H149FB343&)
        TableLo(244) = PROB_DD_SP_FromWords(&HBC3A8BE9&, &H7660A23D&)
        TableHi(245) = PROB_DD_SP_FromWords(&HBFA67C94&, &HF2D4BB58&)
        TableLo(245) = PROB_DD_SP_FromWords(&HBC40413E&, &H6505E603&)
        TableHi(246) = PROB_DD_SP_FromWords(&HBFA466AE&, &HD42DE3EA&)
        TableLo(246) = PROB_DD_SP_FromWords(&H3C4CDD6F&, &H7F4A137E&)
        TableHi(247) = PROB_DD_SP_FromWords(&HBFA252F3&, &H2F8D183F&)
        TableLo(247) = PROB_DD_SP_FromWords(&H3C4947F7&, &H92615916&)
        TableHi(248) = PROB_DD_SP_FromWords(&HBFA0415D&, &H89E74444&)
        TableLo(248) = PROB_DD_SP_FromWords(&HBC4C05CF&, &H1D753622&)
        TableHi(249) = PROB_DD_SP_FromWords(&HBF9C63D2&, &HEC14AAF2&)
        TableLo(249) = PROB_DD_SP_FromWords(&H3C3CE030&, &HA686BD86&)
        TableHi(250) = PROB_DD_SP_FromWords(&HBF984925&, &H28C8CABF&)
        TableLo(250) = PROB_DD_SP_FromWords(&H3C3D192D&, &H0619FA67&)
        TableHi(251) = PROB_DD_SP_FromWords(&HBF9432A9&, &H25980CC1&)
        TableLo(251) = PROB_DD_SP_FromWords(&H3C38CDAF&, &H39004192&)
        TableHi(252) = PROB_DD_SP_FromWords(&HBF902056&, &H58935847&)
        TableLo(252) = PROB_DD_SP_FromWords(&HBC327C8E&, &H8416E71F&)
        TableHi(253) = PROB_DD_SP_FromWords(&HBF882448&, &HA388A2AA&)
        TableLo(253) = PROB_DD_SP_FromWords(&HBC104B16&, &H137F09A0&)
        TableHi(254) = PROB_DD_SP_FromWords(&HBF801015&, &H7588DE71&)
        TableLo(254) = PROB_DD_SP_FromWords(&HBC146662&, &HD417CED0&)
        TableHi(255) = PROB_DD_SP_FromWords(&HBF700805&, &H59588B35&)
        TableLo(255) = PROB_DD_SP_FromWords(&HBC1F9663&, &H8CF63677&)
        TableHi(256) = PROB_DD_SP_FromWords(&H00000000&, &H00000000&)
        TableLo(256) = PROB_DD_SP_FromWords(&H00000000&, &H00000000&)
        Ln2Hi = PROB_DD_SP_FromWords(&H3FE62E42&, &HFEFA39EF&)
        Ln2Lo = PROB_DD_SP_FromWords(&H3C7ABC9E&, &H3B39803F&)
        Sign = 1#
        For J = 0 To 7
            S(J) = Sign / CDbl(J + 3)
            Sign = -Sign
        Next J
        Ready = True
    End If
    Field = PROB_B64_Field(YH)
    E = Field - 1022
    Scale2 = PROB_B64_Pow2(2045 - Field)
    M = YH * Scale2
    K = CLng(Int(M * 256# + 0.5))
    C = CDbl(K) / 256#
    VH = M - C
    VL = YL * Scale2
    PROB_B64_TwoSum VH, VL, WH, WL
    PROB_B64_PairDiv WH, WL, C, UH, UL
    PROB_B64_TwoProd UH, UH, SH, SL
    T = 2# * UH
    T = T * UL
    SL = SL + T
    SH = SH * 0.5
    SL = SL * 0.5
    Poly = S(7)
    For J = 6 To 0 Step -1
        Poly = Poly * UH
        Poly = Poly + S(J)
    Next J
    Cube = UH * UH
    Cube = Cube * UH
    Cube = Cube * Poly
    PROB_B64_PairAdd UH, UL, -SH, -SL, AH, AL
    PROB_B64_PairAdd AH, AL, Cube, 0#, AH, AL
    PROB_B64_PairAdd AH, AL, TableHi(K), TableLo(K), AH, AL
    PROB_B64_PairMul Ln2Hi, Ln2Lo, CDbl(E), EH, EL
    PROB_B64_PairAdd AH, AL, EH, EL, LH, LL
End Sub

Private Sub PROB_B64_Deviance(ByVal A As Double, ByVal X As Double, ByRef DH As Double, ByRef DL As Double)
'==============================================================================
' PROB_B64_Deviance
'------------------------------------------------------------------------------
' PURPOSE
'   Loader's deviance D = A log(A/X) + X - A = A (T - log(1 + T)),
'   T = X/A - 1, as a pair accurate to about 1E-17 absolute.
' NOTES
'   Raises error 5 when X / A has a biased exponent field outside
'   1 .. {RM.EXPONENT_FIELD[1]}; the calling route then declines.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim Q As Double, YH As Double, YL As Double, TH As Double, TL As Double
    Dim LH As Double, LL As Double, GH As Double, GL As Double, Field As Long
    Q = X / A
    Field = PROB_B64_Field(Q)
    If Field < 1 Or Field > 2000 Then Err.Raise 5
    PROB_B64_PairDiv X, 0#, A, YH, YL
    PROB_B64_PairAdd YH, YL, -1#, 0#, TH, TL
    PROB_B64_PairLog YH, YL, LH, LL
    PROB_B64_PairAdd TH, TL, -LH, -LL, GH, GL
    PROB_B64_PairMul GH, GL, A, DH, DL
End Sub

Private Function PROB_B64_Factor(ByVal A As Double, ByVal X As Double) As Double
'==============================================================================
' PROB_B64_Factor
'------------------------------------------------------------------------------
' PURPOSE
'   x^A e^-x / Gamma(A) for A > 0 and X > 0.
'   A > 1: sqrt(A / (2 pi)) exp(-(D + stirlerr(A))), with the exponent
'   kept as a pair, exp(EH) (1 + EL).
'   A <= 1: A e^-X exp(A log X - log Gamma(1 + A)), as the small-shape
'   factor of PROB_TryGammaContinuedFractionQ.
' NOTES
'   Returns 0 where the factor is below about 1E-307 (X >= 708 at A <= 1,
'   EH < -708 above): every probability it scales is then below 1E-300.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim F As Double, LX As Double, EX As Double, Corr As Double
    Dim DH As Double, DL As Double, Stir As Double, EH As Double, EL As Double
    Dim Root As Double, T As Double
    If A <= 1# Then
        If X >= 708# Then
            PROB_B64_Factor = 0#
            Exit Function
        End If
        F = Exp(-X)
        LX = Log(X)
        EX = A * LX - PROB_GammaSmallLogGamma1p(A)
        Corr = Exp(EX)
        F = A * F
        PROB_B64_Factor = F * Corr
        Exit Function
    End If
    PROB_B64_Deviance A, X, DH, DL
    Stir = PROB_StirlingError(A)
    PROB_B64_TwoSum -DH, -Stir, EH, EL
    If EH < -708# Then
        PROB_B64_Factor = 0#
        Exit Function
    End If
    EL = EL - DL
    Root = A / PROB_DD_SP_FromWords(&H401921FB&, &H54442D18&)
    Root = Sqr(Root)
    F = Exp(EH)
    F = Root * F
    T = F * EL
    PROB_B64_Factor = F + T
End Function

Public Function PROB_TryGammaB64SeriesP( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'==============================================================================
' PROB_TryGammaB64SeriesP
'------------------------------------------------------------------------------
' PURPOSE
'   P(A, X) for 0 < X < A + 1 by the lower series in binary64 (#307): the
'   recurrence of PROB_TryGammaSeriesP with a compensated (Kahan) sum, times
'   PROB_B64_Factor. It stops once the term is below an ulp of the sum and the
'   remaining terms, which fall at least geometrically by X / (Ap + 1), sum to
'   at most half an ulp.
' NOTES
'   False (declined) clears Result: invalid arguments, the 100000-iteration
'   cap, a deviance outside its range or any runtime error. The caller then
'   answers with the double-double kernel.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim Ap As Double, SumValue As Double, Del As Double, Carry As Double
    Dim S As Double, T As Double, Room As Double, Bound As Double, Limit As Double
    Dim Eps As Double, HalfEps As Double, IterIdx As Long
    Result = 0#: FailMsg = ""
    On Error GoTo Declined
    If Not (A > 0# And X > 0# And X < A + 1#) Then GoTo Declined
    Eps = PROB_B64_Pow2(971)
    HalfEps = PROB_B64_Pow2(970)
    Ap = A
    SumValue = 1# / A
    Del = SumValue
    Carry = 0#
    For IterIdx = 1 To PROB_GAMMA_MAX_ITER
        Ap = Ap + 1#
        Del = Del * X / Ap
        S = SumValue + Del
        T = S - SumValue
        T = Del - T
        Carry = Carry + T
        SumValue = S
        If Abs(Del) <= Abs(SumValue) * Eps Then
            Room = Ap + 1#
            Room = Room - X
            If Room > 0# Then
                Bound = Del * X
                Limit = SumValue * HalfEps
                Limit = Limit * Room
                If Bound <= Limit Then
                    SumValue = SumValue + Carry
                    Result = SumValue * PROB_B64_Factor(A, X)
                    PROB_TryGammaB64SeriesP = True
                    Exit Function
                End If
            End If
        End If
    Next IterIdx
Declined:
    Result = 0#
    FailMsg = "binary64 Gamma series declined"
End Function

Public Function PROB_TryGammaB64ContinuedFractionQ( _
    ByVal A As Double, _
    ByVal X As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'==============================================================================
' PROB_TryGammaB64ContinuedFractionQ
'------------------------------------------------------------------------------
' PURPOSE
'   Q(A, X) for X >= A + 1 by the continued fraction in binary64 (#307): the
'   modified Lentz recurrence of PROB_TryGammaContinuedFractionQ stopped at
'   machine epsilon at every shape, with its backward re-evaluation at shape 1
'   and below, times PROB_B64_Factor.
' NOTES
'   False (declined) clears Result: invalid arguments, the 100000-iteration
'   cap, a deviance outside its range or any runtime error. The caller then
'   answers with the double-double kernel.
' GENERATED
'   benchmark/gamma_route_study/b64_route_vba.py (#307). Do not edit.
'==============================================================================
    Dim B As Double, C As Double, D As Double, H As Double, An As Double, Del As Double
    Dim Eps As Double, Base As Double, Tail As Double, IterIdx As Long, BackIdx As Long
    Result = 0#: FailMsg = ""
    On Error GoTo Declined
    If Not (A > 0# And X >= A + 1#) Then GoTo Declined
    Eps = PROB_B64_Pow2(971)
    B = X + 1# - A
    If Abs(B) < PROB_FPMIN Then B = PROB_FPMIN
    C = 1# / PROB_FPMIN
    D = 1# / B
    H = D
    For IterIdx = 1 To PROB_GAMMA_MAX_ITER
        An = -CDbl(IterIdx) * (CDbl(IterIdx) - A)
        B = B + 2#
        D = An * D + B
        If Abs(D) < PROB_FPMIN Then D = PROB_FPMIN
        C = B + An / C
        If Abs(C) < PROB_FPMIN Then C = PROB_FPMIN
        D = 1# / D
        Del = D * C
        H = H * Del
        If Abs(Del - 1#) <= Eps Then
            If A <= 1# Then
                Base = X + 1# - A
                Tail = 0#
                For BackIdx = IterIdx To 1 Step -1
                    Tail = (-CDbl(BackIdx) * (CDbl(BackIdx) - A)) / (Base + 2# * CDbl(BackIdx) + Tail)
                Next BackIdx
                Tail = Base + Tail
                H = 1# / Tail
            End If
            Result = PROB_B64_Factor(A, X) * H
            PROB_TryGammaB64ContinuedFractionQ = True
            Exit Function
        End If
    Next IterIdx
Declined:
    Result = 0#
    FailMsg = "binary64 Gamma continued fraction declined"
End Function

' END generated binary64 Gamma route (#307)
