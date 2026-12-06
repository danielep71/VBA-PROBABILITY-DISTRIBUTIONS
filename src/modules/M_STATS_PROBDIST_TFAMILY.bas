Attribute VB_Name = "M_STATS_PROBDIST_TFAMILY"
Option Explicit

'==============================================================================
' M_STATS_PROBDIST_TFAMILY
'------------------------------------------------------------------------------
' PURPOSE
'   Provides worksheet-facing functions for the Student t, chi-square and F
'   distributions: density, left-tail cumulative probability, right-tail
'   survival probability and inverse cumulative probability.
'
' WHY THIS EXISTS
'   These distributions form the classical test-statistic family:
'
'     - Student t models a standardized estimate with an estimated variance.
'     - Chi-square models sums of squared standardized normal variables.
'     - F models a ratio of scaled chi-square variables.
'
'   Their cumulative and survival functions reduce to the regularized
'   incomplete beta or incomplete gamma functions. Keeping the public wrappers
'   in one module makes validation, tail orientation, error handling and
'   worksheet behavior consistent across the family.
'
' PUBLIC SURFACE (12 UDFs)
'   Student t
'     K_STATS_StudentT_Density
'     K_STATS_StudentT_Cumulative
'     K_STATS_StudentT_Survival
'     K_STATS_StudentT_InverseCumulative
'
'   Chi-square
'     K_STATS_ChiSquare_Density
'     K_STATS_ChiSquare_Cumulative
'     K_STATS_ChiSquare_Survival
'     K_STATS_ChiSquare_InverseCumulative
'
'   F
'     K_STATS_F_Density
'     K_STATS_F_Cumulative
'     K_STATS_F_Survival
'     K_STATS_F_InverseCumulative
'
' WORKSHEET EQUIVALENTS
'   K_STATS_StudentT_Density              T.DIST(X, DF, FALSE)
'   K_STATS_StudentT_Cumulative           T.DIST(X, DF, TRUE)
'   K_STATS_StudentT_Survival             T.DIST.RT(X, DF)
'   K_STATS_StudentT_InverseCumulative    T.INV(P, DF)
'
'   K_STATS_ChiSquare_Density             CHISQ.DIST(X, DF, FALSE)
'   K_STATS_ChiSquare_Cumulative          CHISQ.DIST(X, DF, TRUE)
'   K_STATS_ChiSquare_Survival            CHISQ.DIST.RT(X, DF)
'   K_STATS_ChiSquare_InverseCumulative   CHISQ.INV(P, DF)
'
'   K_STATS_F_Density                     F.DIST(X, DF1, DF2, FALSE)
'   K_STATS_F_Cumulative                  F.DIST(X, DF1, DF2, TRUE)
'   K_STATS_F_Survival                    F.DIST.RT(X, DF1, DF2)
'   K_STATS_F_InverseCumulative           F.INV(P, DF1, DF2)
'
' PARAMETERIZATION
'   - Degrees of freedom are accepted as positive real numbers.
'   - Degree parameters are restricted to the numerical range supported by the
'     shared special-function kernels.
'   - Student t survival accepts negative X, unlike Excel T.DIST.RT.
'
' NUMERICAL DESIGN
'   Student t density
'     Uses a logarithmic density and PROB_LogGammaHalfDiff so large degrees of
'     freedom do not subtract two nearly equal log-gamma values.
'
'   Student t cumulative and survival
'     Use exact closed forms for one and two degrees of freedom. From 1E5
'     degrees of freedom the tail comes from an order-5 expansion up to
'     Abs(t) = 8 (#34) and from a near-one incomplete-beta route above it
'     (#213). Other cases use the incomplete-beta transformation with both
'     complementary beta arguments formed directly. Tiny arguments use a local
'     central-mass expansion.
'
'   Student t inverse
'     Uses exact closed forms for one and two degrees of freedom. Very small
'     degrees of freedom use direct beta inversion. The general branch uses a
'     Cornish-Fisher seed followed by safeguarded Newton iteration and bisection.
'     No artificial quantile ceiling is imposed; actual Double overflow is
'     detected through the shared arithmetic Try-contract.
'
'   Chi-square
'     Uses the regularized incomplete gamma functions P(DF / 2, X / 2) and
'     Q(DF / 2, X / 2). Quantiles use PROB_TryGammaInvPScaled, at the final scale.
'
'   F
'     Uses a log-ratio logistic pair to form r / (1 + r) and 1 / (1 + r), where
'     r = X * DF1 / DF2. Neither r nor the degree ratio is formed directly.
'     The quantile is reconstructed in the logarithmic domain from the beta root
'     and its explicitly returned complement.
'
' DESIGN PRINCIPLES
'   - Public worksheet functions return Variant so failures can return CVErr.
'   - Invalid domains are rejected explicitly and are never silently repaired.
'   - Predictable numerical failure returns CVErr(xlErrNum).
'   - Unexpected runtime failure returns CVErr(xlErrValue).
'   - Mathematically valid underflow returns zero.
'   - Right-tail probabilities are evaluated directly, not as 1 minus the CDF.
'   - No public function raises a MsgBox.
'
' ERROR POLICY
'   - Invalid parameters, density poles, non-convergence and predictable
'     overflow return CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostics are written to the optional Status argument.
'   - Application.StatusBar is not written by this module.
'
' ACCURACY REFERENCE
'   The authoritative, regime-specific measured accuracy contracts for every
'   function in this module (Student t, Chi-square, and F density / cumulative /
'   survival / quantile) live in benchmark/accuracy_contracts.csv and are
'   rendered into benchmark/README.md by render_contract_table.py. Those
'   thresholds are validated and frozen against an independent holdout; consult
'   the registry rather than duplicating numbers here, which drift out of date.
'
' DEPENDENCIES
'   - M_STATS_PROBDIST_CORE
'       PROB_EPS
'       PROB_PI
'       PROB_IsFinite
'       PROB_IsPositiveWithinSupportedMagnitude
'       PROB_IsValidProbabilityOpen
'       PROB_TryAdd
'       PROB_TryMultiply
'       PROB_TryDivide
'       PROB_TryExp
'       PROB_Log1p
'       PROB_SetStatus
'       PROB_NormalInvCDFRaw
'
'   - M_STATS_PROBDIST_SPECIALFUNCS
'       PROB_LogGammaHalfDiff
'       PROB_TryGammaLogPdf
'       PROB_TryBetaLogPdf
'       PROB_TryGammaRoutedP
'       PROB_TryGammaRoutedQ
'       PROB_TryGammaInvPScaled
'       PROB_TryBetaRegularized
'       PROB_TryBetaInvRegularized
'       PROB_DENSITY_SHAPE_MAX
'
' NOTES
'   - Chi-square density is unbounded at X = 0 when DF < 2.
'   - F density is unbounded at X = 0 when DF1 < 2.
'   - Those density poles return CVErr(xlErrNum).
'   - The survival functions should be used for small right-tail probabilities;
'     subtracting a CDF from one loses the tail once the CDF rounds to one.
'   - Degrees of freedom validate against a representational bound, which is NOT
'     an accuracy guarantee. Accuracy is governed separately, and every public
'     function here except K_STATS_StudentT_Density enforces a MEASURED
'     envelope: degrees of freedom beyond it are REJECTED with CVErr(xlErrNum)
'     rather than returning a silently inaccurate value. The Student t density
'     is deliberately uncapped; see its header.
'
'     THE EXACT CAPS ARE NOT REPEATED HERE. They live in the PROB_*_MAX_DF
'     constants below and in benchmark/numerical_limitations.csv, and they have
'     moved as measurement improved - the F cap alone went from 1E5 to 1E10 once
'     CR-P1-02 removed the prefactor cancellation the original bound had actually
'     been measuring. Restating them in prose is how this header came to
'     contradict the code; see PROB_F_ValidateEnvelope, PROB_T_ValidateEnvelope
'     and PROB_CHI_ValidateEnvelope for the authoritative values and rationale.
'
'     The chi-square and F densities carry their own separate envelope
'     (PROB_DENSITY_SHAPE_MAX); the Student t density carries none
'     (benchmark/t_density_large_df). None of the densities is governed by the
'     df caps above.
'==============================================================================


'==============================================================================
' PRIVATE CONSTANTS
'==============================================================================

'Maximum safeguarded Newton iterations for the Student t quantile
Private Const PROB_T_INV_MAX_ITER As Long = 500
Private Const PROB_F_MAX_DF       As Double = 10000000000# 'Validated F accuracy envelope; both df must be <= this. Applies to the cumulative, survival AND inverse: benchmark/inverse_probe found no inverse refusals to df 2E10, including the unbalanced ratios that had been assumed to fail; unbalanced and large-df inverse rows lost relative accuracy until #35 (measured, benchmark/envelope_probe + benchmark/inverse_probe)
Private Const PROB_T_MAX_DF       As Double = 100000000# 'Validated Student t accuracy envelope; df must be <= this (measured, benchmark/envelope_probe, 2026-07-29)
Private Const PROB_CHI_MAX_DF     As Double = 100000000# 'Chi-square envelope; validated to 1E8 (measured, benchmark/envelope_probe, 2026-07-29). The incomplete-gamma iteration caps lie above it: near X = df the scaled pair (#26) caps from df of about 2.1E8 and its binary64 fallback from about 3.8E8

'Student t large-df upper tail (#34; benchmark/student_t_large_df_study,
'PRODUCTION_PREREGISTRATION.md). For DegreesFreedom >= PROB_T_LDF_MIN_DF and
'Abs(X) <= PROB_T_LDF_MAX_ABS_T the tail is the order-5 expansion
'
'    S(t; df) = Q(t) + phi(t) * Sum(k = 1..5) g_k(t) / df ^ k,
'
'with g_k(t) = t * P_k(t ^ 2). PROB_T_LDF_Gk_j is the coefficient of U ^ j in
'P_k: the Double nearest the exact rational of coefficients.json, written as a
'hi + lo pair of 15-digit literals whose Double sum is exactly that Double.
'test_vba_large_df_source.py checks every pair. Do not retype or round them.
Private Const PROB_T_LDF_MIN_DF   As Double = 100000#  'Smallest df the expansion serves
Private Const PROB_T_LDF_MAX_ABS_T As Double = 8#      'Largest Abs(X) the expansion serves
Private Const PROB_T_NEAR_ONE_MAX_ABS_T As Double = 1E+100 'Largest Abs(X) squared directly above it (#213)
Private Const PROB_T_NEAR_ONE_BELOW_MAX_ABS_T As Double = 16# 'Largest Abs(X) squared directly below that df; above it the pair route answers (#365)
Private Const PROB_T_INV_SQRT_TWO_PI As Double = _
    0.398942280401433 - 2.77555756156289E-16
Private Const PROB_T_LDF_G1_0 As Double = 0.25
Private Const PROB_T_LDF_G1_1 As Double = 0.25
Private Const PROB_T_LDF_G2_0 As Double = -0.03125
Private Const PROB_T_LDF_G2_1 As Double = -5.20833333333333E-02 - 3.46944695195361E-17
Private Const PROB_T_LDF_G2_2 As Double = -7.29166666666667E-02 + 2.77555756156289E-17
Private Const PROB_T_LDF_G2_3 As Double = 0.03125
Private Const PROB_T_LDF_G3_0 As Double = -0.0390625
Private Const PROB_T_LDF_G3_1 As Double = -0.0078125
Private Const PROB_T_LDF_G3_2 As Double = 0.015625
Private Const PROB_T_LDF_G3_3 As Double = 3.64583333333333E-02 + 3.46944695195361E-17
Private Const PROB_T_LDF_G3_4 As Double = -2.86458333333333E-02 - 3.12250225675825E-17
Private Const PROB_T_LDF_G3_5 As Double = 2.60416666666667E-03 - 3.46944695195361E-18
Private Const PROB_T_LDF_G4_0 As Double = 1.025390625E-02
Private Const PROB_T_LDF_G4_1 As Double = 9.92838541666667E-03 - 3.46944695195361E-18
Private Const PROB_T_LDF_G4_2 As Double = -2.31119791666667E-03 + 3.46944695195361E-18
Private Const PROB_T_LDF_G4_3 As Double = -1.01888020833333E-02 - 3.29597460435593E-17
Private Const PROB_T_LDF_G4_4 As Double = -2.32313368055556E-02 + 4.5102810375397E-17
Private Const PROB_T_LDF_G4_5 As Double = 2.41427951388889E-02 - 1.04083408558608E-17
Private Const PROB_T_LDF_G4_6 As Double = -4.06901041666667E-03 + 3.46944695195361E-18
Private Const PROB_T_LDF_G4_7 As Double = 1.62760416666667E-04 - 3.52365706057789E-19
Private Const PROB_T_LDF_G5_0 As Double = 4.87060546875E-02
Private Const PROB_T_LDF_G5_1 As Double = 1.45263671875E-02
Private Const PROB_T_LDF_G5_2 As Double = 0.00048828125
Private Const PROB_T_LDF_G5_3 As Double = 3.09244791666667E-03 - 3.46944695195361E-18
Private Const PROB_T_LDF_G5_4 As Double = 6.75455729166667E-03 - 3.46944695195361E-18
Private Const PROB_T_LDF_G5_5 As Double = 1.6259765625E-02
Private Const PROB_T_LDF_G5_6 As Double = -2.03884548611111E-02 - 1.04083408558608E-17
Private Const PROB_T_LDF_G5_7 As Double = 4.78515625E-03
Private Const PROB_T_LDF_G5_8 As Double = -3.60785590277778E-04 + 2.16840434497101E-19
Private Const PROB_T_LDF_G5_9 As Double = 8.13802083333333E-06 + 3.3881317890172E-21
'Inverse polish (#34, INVERSE_PREREGISTRATION.md): after the Newton loop of
'PROB_TryStudentTInvTail converges, up to PROB_T_LDF_POLISH_STEPS plain Newton
'steps on the large-df route, for df >= PROB_T_LDF_MIN_DF and a target tail of
'at most PROB_T_LDF_POLISH_MAX_TAIL. The loop stops on a 1E-15 relative step,
'which can leave the quantile several Doubles from the root.
Private Const PROB_T_LDF_POLISH_STEPS As Long = 3        'Newton steps at most
Private Const PROB_T_LDF_POLISH_MAX_TAIL As Double = 0.4 'Largest target tail polished

'==============================================================================
' PUBLIC - STUDENT T
'==============================================================================

Public Function K_STATS_StudentT_Density( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'------------------------------------------------------------------------------
'                         RETURN THE STUDENT T DENSITY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Student t probability density function at X.
'
' WHY THIS EXISTS
'   Student t densities are used in regression diagnostics, likelihood examples,
'   robust residual analysis and inference with an estimated variance.
'
' INPUTS
'   X
'     Evaluation point.
'
'   DegreesFreedom
'     Student t degrees of freedom.
'     Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'     Empty on success.
'     Populated on failure.
'
' RETURNS
'   Variant
'     Success => Double density value.
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   This density carries NO accuracy envelope, and that is measured rather than
'   an oversight. Unlike the Gamma, Beta, ChiSquare and F densities, it needs
'   LogGamma((df+1)/2) - LogGamma(df/2), which PROB_LogGammaHalfDiff evaluates
'   by an asymptotic series in 1/Z instead of subtracting two large log-gammas,
'   so the cancellation that limits the others never forms. Measured
'   machine-precise to df 1E20 in benchmark/t_density_large_df; a cap here
'   would reject correct results.
'     - Validates X and DegreesFreedom.
'     - Uses the log-density form for numerical stability.
'     - Underflow of the far tail is a valid zero.
'     - The density comes from PROB_TryStudentTPDF, which the paragraph
'       above describes. Where PROB_PairRouteNeeded says it is not enough (a
'       large logarithm), where it underflowed or where it failed, it comes
'       from PROB_TryStudentTDensityPair, Loader's form with its large terms
'       as pairs of Doubles (#501, #513)
'
' ERROR POLICY
'   Invalid numeric domains return CVErr(xlErrNum).
'   Unexpected runtime errors return CVErr(xlErrValue).
'   Detailed diagnostic messages are written to Status.
'   No MsgBox is raised.
'
' DEPENDENCIES
'   PROB_TF_ValidateXAndDF
'   PROB_TryStudentTDensityPair
'   PROB_PairRouteNeeded
'   PROB_TryStudentTPDF
'   PROB_SetStatus
'
' NOTES
'   Envelope and dependency documentation brought current
'
' WORKSHEET EQUIVALENT
'   T.DIST(X, DegreesFreedom, FALSE)
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Density             As Double          'Computed density
    Dim FailMsg             As String          'Detailed failure message
    Dim PairDensity         As Double          'Density from the pair route
    Dim KernelOK            As Boolean         'TRUE when the kernel returned the density
    Dim NeedPair            As Boolean         'TRUE where the pair route is to answer

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate Student t inputs
        If Not PROB_TF_ValidateXAndDF( _
            X, _
            DegreesFreedom, _
            FailMsg, _
            "DegreesFreedom") Then GoTo Fail_Num

'------------------------------------------------------------------------------
' COMPUTE DENSITY
'------------------------------------------------------------------------------
    'Take the density from the kernel in one Double first
        KernelOK = PROB_TryStudentTPDF(X, DegreesFreedom, Density, FailMsg)
    'Take Loader's form with pairs (#501) where the logarithm of the density is
    'large enough for the kernel to lose digits, where it underflowed, or where
    'it failed (#513)
        If Not KernelOK Then
            NeedPair = True
        ElseIf Density <= 0# Then
            NeedPair = True
        Else
            NeedPair = PROB_PairRouteNeeded(Log(Density), 0#, PROB_PAIR_GATE_SHAPE)
        End If
        If NeedPair Then
            If PROB_TryStudentTDensityPair(X, DegreesFreedom, PairDensity) Then
                Density = PairDensity
                KernelOK = True
                FailMsg = vbNullString
            End If
        End If
        If Not KernelOK Then GoTo Fail_Num

    'Return the density
        K_STATS_StudentT_Density = Density

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_StudentT_Density = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_StudentT_Density: " & Err.Description
    'Return worksheet value error
        K_STATS_StudentT_Density = CVErr(xlErrValue)

End Function

Public Function K_STATS_StudentT_Cumulative( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'==============================================================================
' K_STATS_StudentT_Cumulative
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the left-tail Student t cumulative distribution function at X.
'
' WHY THIS EXISTS
'   Student t cumulative probabilities are used for regression t-statistics,
'   confidence intervals, residual diagnostics and p-value calculations.
'
' WORKSHEET EQUIVALENT
'   T.DIST(X, DegreesFreedom, TRUE)
'
' INPUTS
'   X
'     Evaluation point.
'
'   DegreesFreedom
'     Student t degrees of freedom.
'     Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double cumulative probability P(T <= X).
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_T_MAX_DF are REJECTED with CVErr(xlErrNum)
'   rather than answered inaccurately; see PROB_T_ValidateEnvelope.
'   - Computes the left tail directly for X < 0, and as 1 minus the right tail
'     for X >= 0. Both arrangements keep full precision on the side that carries
'     the information.
'   - For a small-magnitude right-tail probability, prefer
'     K_STATS_StudentT_Survival.
'
' ERROR POLICY
'   - Invalid numeric domains return CVErr(xlErrNum).
'   - Non-convergence returns CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostic messages are written to Status.
'   - No MsgBox is raised.
'
' DEPENDENCIES
'   - PROB_TF_ValidateXAndDF
'   - PROB_T_ValidateEnvelope
'   - PROB_TryStudentTTail
'   - PROB_SetStatus
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Tail                As Double          'Right-tail probability at Abs(X)
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate Student t inputs
        If Not PROB_TF_ValidateXAndDF( _
            X, _
            DegreesFreedom, _
            FailMsg, _
            "DegreesFreedom") Then GoTo Fail_Num

'------------------------------------------------------------------------------
' COMPUTE CUMULATIVE PROBABILITY
'------------------------------------------------------------------------------
    'Evaluate the right tail at Abs(X)
        If Not PROB_TryStudentTTail(Abs(X), DegreesFreedom, Tail, FailMsg) Then GoTo Fail_Num

    'Map the tail into the left-tail CDF by symmetry
        If X < 0# Then
            K_STATS_StudentT_Cumulative = Tail
        Else
            K_STATS_StudentT_Cumulative = 1# - Tail
        End If

    'Enforce the measured Student t accuracy envelope. It guards the
    'incomplete-beta tail only; K_STATS_StudentT_Density does not call it. A
    'clean CVErr beats a silent error.
        If Not PROB_T_ValidateEnvelope(DegreesFreedom, PROB_T_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function

'------------------------------------------------------------------------------
' FAIL - NUMERIC
'------------------------------------------------------------------------------
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_StudentT_Cumulative = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_StudentT_Cumulative: " & Err.Description
    'Return worksheet value error
        K_STATS_StudentT_Cumulative = CVErr(xlErrValue)
End Function

Public Function K_STATS_StudentT_Survival( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'==============================================================================
' K_STATS_StudentT_Survival
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the right-tail Student t probability P(T > X).
'
' WHY THIS EXISTS
'   This is the one-sided p-value of a t-statistic. It cannot be obtained from
'   the CDF: 1 - K_STATS_StudentT_Cumulative(20, 30) evaluates to exactly zero,
'   while the true right tail is 3.3745418329E-19. Every right-tail probability
'   below about 1E-16 is invisible to a CDF-based calculation.
'
' WORKSHEET EQUIVALENT
'   T.DIST.RT(X, DegreesFreedom), which Excel restricts to X >= 0. This function
'   accepts any finite X.
'
' INPUTS
'   X
'     Evaluation point.
'
'   DegreesFreedom
'     Student t degrees of freedom.
'     Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double right-tail probability P(T > X).
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' ERROR POLICY
'   Degrees of freedom beyond PROB_T_MAX_DF are REJECTED with CVErr(xlErrNum)
'   rather than answered inaccurately; see PROB_T_ValidateEnvelope.
'   - Invalid numeric domains return CVErr(xlErrNum).
'   - Non-convergence returns CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostic messages are written to Status.
'   - No MsgBox is raised.
'
' DEPENDENCIES
'   - PROB_TF_ValidateXAndDF
'   - PROB_T_ValidateEnvelope
'   - PROB_TryStudentTTail
'   - PROB_SetStatus
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Tail                As Double          'Right-tail probability at Abs(X)
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate Student t inputs
        If Not PROB_TF_ValidateXAndDF( _
            X, _
            DegreesFreedom, _
            FailMsg, _
            "DegreesFreedom") Then GoTo Fail_Num

'------------------------------------------------------------------------------
' COMPUTE SURVIVAL PROBABILITY
'------------------------------------------------------------------------------
    'Evaluate the right tail at Abs(X)
        If Not PROB_TryStudentTTail(Abs(X), DegreesFreedom, Tail, FailMsg) Then GoTo Fail_Num

    'Map the tail into the survival function by symmetry
        If X > 0# Then
            K_STATS_StudentT_Survival = Tail
        Else
            K_STATS_StudentT_Survival = 1# - Tail
        End If

    'Enforce the measured Student t accuracy envelope. It guards the
    'incomplete-beta tail only; K_STATS_StudentT_Density does not call it. A
    'clean CVErr beats a silent error.
        If Not PROB_T_ValidateEnvelope(DegreesFreedom, PROB_T_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function

'------------------------------------------------------------------------------
' FAIL - NUMERIC
'------------------------------------------------------------------------------
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_StudentT_Survival = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_StudentT_Survival: " & Err.Description
    'Return worksheet value error
        K_STATS_StudentT_Survival = CVErr(xlErrValue)
End Function

Public Function K_STATS_StudentT_InverseCumulative( _
    ByVal Probability As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'==============================================================================
' K_STATS_StudentT_InverseCumulative
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the inverse left-tail Student t cumulative distribution function.
'
' WHY THIS EXISTS
'   Student t quantiles are required for confidence intervals, hypothesis tests
'   and regression coefficient inference.
'
' WORKSHEET EQUIVALENT
'   T.INV(Probability, DegreesFreedom)
'
' INPUTS
'   Probability
'     Left-tail probability.
'     Must be strictly between 0 and 1.
'
'   DegreesFreedom
'     Student t degrees of freedom.
'     Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double quantile x such that P(T <= x) = Probability.
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_T_MAX_DF are REJECTED with CVErr(xlErrNum);
'   the inverse shares the forward cap (see PROB_T_ValidateEnvelope).
'   - Reduces by symmetry to the right tail, taking the complement as 1 -
'     Probability, which is exact for Probability >= 0.5.
'   - Inverts the survival function rather than the CDF. Inverting the CDF in the
'     right tail is ill-conditioned regardless of the root finder used: at
'     Probability = 1 - 1E-12 the CDF is known only to about 1E-4 relative, so the
'     quantile inherits that error.
'   - Uses exact closed forms at DegreesFreedom = 1 and 2, direct
'     incomplete-beta inversion for DegreesFreedom < 0.5, and otherwise a
'     Cornish-Fisher seed refined by safeguarded Newton with bisection.
'   - Imposes no artificial quantile cap. Guarded arithmetic detects the
'     actual Double boundary.
'
' ERROR POLICY
'   - Invalid numeric domains return CVErr(xlErrNum).
'   - Non-convergence returns CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostic messages are written to Status.
'   - No MsgBox is raised.
'
' DEPENDENCIES
'   - PROB_IsValidProbabilityOpen
'   - PROB_TF_ValidateDF
'   - PROB_T_ValidateEnvelope
'   - PROB_TryStudentTInvTail
'   - PROB_SetStatus
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Quantile            As Double          'Non-negative quantile magnitude
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate probability domain
        If Not PROB_IsValidProbabilityOpen(Probability) Then
            FailMsg = "Probability must be strictly between 0 and 1"
            GoTo Fail_Num
        End If

    'Validate the degree parameter and its half-degree kernel argument
        If Not PROB_TF_ValidateDF( _
            DegreesFreedom, "DegreesFreedom", FailMsg) Then
            GoTo Fail_Num
        End If

    'Enforce the measured Student t accuracy envelope, shared with the forward
    'tail; K_STATS_StudentT_Density does not call it. A clean CVErr beats a
    'silent error.
        If Not PROB_T_ValidateEnvelope(DegreesFreedom, PROB_T_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' COMPUTE QUANTILE
'------------------------------------------------------------------------------
    'Return zero at the median
        If Probability = 0.5 Then
            K_STATS_StudentT_InverseCumulative = 0#
            GoTo Return_Success
        End If

    'Invert the right tail; 1 - Probability is exact for Probability >= 0.5
        If Probability > 0.5 Then
            If Not PROB_TryStudentTInvTail( _
                1# - Probability, DegreesFreedom, Quantile, FailMsg) Then GoTo Fail_Num
            K_STATS_StudentT_InverseCumulative = Quantile
        Else
            If Not PROB_TryStudentTInvTail( _
                Probability, DegreesFreedom, Quantile, FailMsg) Then GoTo Fail_Num
            K_STATS_StudentT_InverseCumulative = -Quantile
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function

'------------------------------------------------------------------------------
' FAIL - NUMERIC
'------------------------------------------------------------------------------
Fail_Num:
    'Populate a fallback failure message if required
        If Len(FailMsg) = 0 Then FailMsg = "Invalid inputs for Student t inverse cumulative distribution"
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_StudentT_InverseCumulative = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_StudentT_InverseCumulative: " & Err.Description
    'Return worksheet value error
        K_STATS_StudentT_InverseCumulative = CVErr(xlErrValue)
End Function

'==============================================================================
' PUBLIC - CHI-SQUARE
'==============================================================================

Public Function K_STATS_ChiSquare_Density( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'------------------------------------------------------------------------------
'                        RETURN THE CHI-SQUARE DENSITY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the chi-square probability density function at X
'
' WHY THIS EXISTS
'   Chi-square densities appear in likelihood surfaces, Bayesian variance
'   priors and simulation acceptance ratios
'
' INPUTS
'   X
'     Evaluation point
'     The density is zero for X < 0
'
'   DegreesFreedom
'     Chi-square degrees of freedom
'     Must be strictly positive
'
'   Status
'     Optional ByRef diagnostic message
'
' RETURNS
'   Variant
'     Success => Double density value
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue)
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_DENSITY_SHAPE_MAX are REJECTED. The density
'   carries its OWN envelope, separate from PROB_CHI_MAX_DF, which governs the
'   chi-square probability surfaces
'     - Returns 0 for X < 0
'     - At X = 0 the density is 0 for df > 2, 0.5 for df = 2, and unbounded
'       for df < 2. The unbounded case returns CVErr(xlErrNum), matching Excel
'     - On the direct branch the log-density comes from PROB_TryGammaLogPdf.
'       Where PROB_PairRouteNeeded says it is not enough (a large logarithm,
'       or df / 2 of PROB_PAIR_GATE_SHAPE_SMALL or more), or where it failed,
'       the density comes from PROB_TryGammaDensityPair at Shape = df / 2
'       and scale 2, which carries the deviance as a pair (#498, #513)
'
' ERROR POLICY
'   Invalid numeric domains return CVErr(xlErrNum)
'   Overflow returns CVErr(xlErrNum)
'   Unexpected runtime errors return CVErr(xlErrValue)
'   Detailed diagnostic messages are written to Status
'   No MsgBox is raised
'
' DEPENDENCIES
'   PROB_TF_ValidateXAndDF, PROB_TryGammaDensityPair, PROB_TryGammaLogPdf,
'   PROB_PairRouteNeeded,
'   PROB_TryExp, PROB_SetStatus
'
' NOTES
'   None
'
' WORKSHEET EQUIVALENT
'   CHISQ.DIST(X, DegreesFreedom, FALSE)
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HalfDF              As Double          'DegreesFreedom / 2
    Dim StandardX           As Double          'X / 2, as stored
    Dim LogDensity          As Double          'Log-density value
    Dim Density             As Double          'Density value
    Dim FailMsg             As String          'Detailed failure message
    Dim KernelOK            As Boolean         'TRUE when the kernel returned the log-density

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate chi-square inputs
        If Not PROB_TF_ValidateXAndDF( _
            X, _
            DegreesFreedom, _
            FailMsg, _
            "DegreesFreedom") Then GoTo Fail_Num

'------------------------------------------------------------------------------
' HANDLE THE SUPPORT EDGE
'------------------------------------------------------------------------------
    'Return zero outside the support
        If X < 0# Then
            K_STATS_ChiSquare_Density = 0#
            GoTo Return_Success
        End If

    'Enforce the validated large-shape density envelope (measured to df 1E20 in
    'benchmark/density_large_shape). A clean CVErr beats a silent inaccuracy.
        If DegreesFreedom > PROB_DENSITY_SHAPE_MAX Then
            FailMsg = _
                "Chi-square degrees of freedom exceed the validated density " & _
                "accuracy envelope (df must be <= 1E20)"
            GoTo Fail_Num
        End If

    'Handle the origin, where the density is 0, 0.5 or unbounded
        If X = 0# Then
            If DegreesFreedom < 2# Then
                FailMsg = "Chi-square density is unbounded at X = 0 when DegreesFreedom < 2"
                GoTo Fail_Num
            ElseIf DegreesFreedom = 2# Then
                K_STATS_ChiSquare_Density = 0.5
            Else
                K_STATS_ChiSquare_Density = 0#
            End If
            GoTo Return_Success
        End If

'------------------------------------------------------------------------------
' COMPUTE DENSITY
'------------------------------------------------------------------------------
    'Compute half degrees of freedom
        HalfDF = 0.5 * DegreesFreedom

    'Store the standardized argument X / 2
        StandardX = 0.5 * X

    'A positive X whose half is stored as zero, or as a subnormal below the
    'measured cutoff, takes the log-domain form. Every other argument takes the
    'Loader log-density of the shared Gamma kernel (#13), and the pair deviance
    'of the Gamma density at Shape=df/2, Scale=2 (#498) where the logarithm or
    'the shape is large enough for that to lose digits, or where the kernel
    'failed (#513)
        If PROB_ClassifyPositiveRatio(True, StandardX, PROB_PRS_CUTOFF_48BIT) _
            = PROB_PRC_DIRECT Then
            KernelOK = PROB_TryGammaLogPdf(StandardX, HalfDF, Log(X) - Log(2#), Log(2#), _
                                           LogDensity, FailMsg)
            If (Not KernelOK) Or _
                PROB_PairRouteNeeded(LogDensity, HalfDF, PROB_PAIR_GATE_SHAPE_SMALL) Then
                If PROB_TryGammaDensityPair(X, HalfDF, 2#, Log(X) - Log(2#), Log(2#), _
                                            Density) Then
                    K_STATS_ChiSquare_Density = Density
                    GoTo Return_Success
                End If
            End If
            If Not KernelOK Then GoTo Fail_Num
        Else
            If Not PROB_TryPositiveRatioLogPdf(HalfDF, Log(X) - Log(2#), StandardX, _
                                               Log(2#), LogDensity, FailMsg) Then
                GoTo Fail_Num
            End If
        End If

    'Exponentiate; underflow to zero is a valid result
        If Not PROB_TryExp(LogDensity, Density) Then
            FailMsg = "Chi-square density overflowed a Double"
            GoTo Fail_Num
        End If

    'Return the density
        K_STATS_ChiSquare_Density = Density

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_ChiSquare_Density = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_ChiSquare_Density: " & Err.Description
    'Return worksheet value error
        K_STATS_ChiSquare_Density = CVErr(xlErrValue)

End Function

Public Function K_STATS_ChiSquare_Cumulative( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'==============================================================================
' K_STATS_ChiSquare_Cumulative
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the left-tail chi-square cumulative distribution function at X.
'
' WHY THIS EXISTS
'   Chi-square cumulative probabilities are used in goodness-of-fit tests,
'   likelihood-ratio tests, variance tests and model-validation diagnostics.
'
' WORKSHEET EQUIVALENT
'   CHISQ.DIST(X, DegreesFreedom, TRUE)
'
' INPUTS
'   X
'     Evaluation point.
'     For X <= 0, the cumulative probability is 0.
'
'   DegreesFreedom
'     Chi-square degrees of freedom.
'     Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double cumulative probability P(ChiSq <= X).
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_CHI_MAX_DF are REJECTED with CVErr(xlErrNum).
'   That cap is a REACHABILITY limit, not an accuracy one: the lower-tail series
'   exhausts PROB_GAMMA_MAX_ITER above it. See PROB_CHI_ValidateEnvelope.
'   - Returns 0 for X <= 0.
'   - Computes P(DegreesFreedom / 2, X / 2), the regularized lower incomplete
'     gamma function.
'   - Non-convergence of the underlying series or continued fraction returns
'     CVErr(xlErrNum). A partial sum is never returned.
'
' ERROR POLICY
'   - Invalid numeric domains return CVErr(xlErrNum).
'   - Non-convergence returns CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostic messages are written to Status.
'   - No MsgBox is raised.
'
' DEPENDENCIES
'   - PROB_TF_ValidateXAndDF
'   - PROB_CHI_ValidateEnvelope
'   - PROB_TryGammaRoutedP
'   - PROB_SetStatus
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Value               As Double          'Cumulative probability
    Dim StandardX           As Double          'X / 2, as stored
    Dim Complement          As Double          'Upper tail from the recovery kernel, unused
    Dim Doubled             As Double          'Twice the stored half, to test the halving
    Dim RatioClass          As PROB_PositiveRatioClass 'Evaluation path of the stored half
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate chi-square inputs
        If Not PROB_TF_ValidateXAndDF( _
            X, _
            DegreesFreedom, _
            FailMsg, _
            "DegreesFreedom") Then GoTo Fail_Num

'------------------------------------------------------------------------------
' COMPUTE CUMULATIVE PROBABILITY
'------------------------------------------------------------------------------
    'Return zero for values outside the positive support
        If X <= 0# Then
            K_STATS_ChiSquare_Cumulative = 0#
            GoTo Return_Success
        End If

    'Enforce the chi-square envelope (the end of the measured range on the
    'incomplete-gamma path; the density is closed-form and carries its own
    'separate envelope). A clean CVErr beats a silent error.
        If Not PROB_CHI_ValidateEnvelope(DegreesFreedom, PROB_CHI_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

    'Store the standardized argument X / 2
        StandardX = 0.5 * X

    'Store twice the halved argument: doubling is exact, so it equals X
    'exactly when the halving did not round
        Doubled = 2# * StandardX

    'Classify the stored half. A zero is always recovered: the kernel would
    'read it as the support origin. A subnormal below the 40-bit cutoff is
    'recovered only when the halving rounded: the direct path is accurate
    'to a few 1E-15 for the argument it receives, far inside the recovery's
    '1E-13, so an exact half is better left to it (#13, Amendment 1 in
    'benchmark/positive_ratio_subnormal; #314 for the direct path)
        RatioClass = PROB_ClassifyPositiveRatio(True, StandardX, PROB_PRS_CUTOFF_40BIT)
        If RatioClass = PROB_PRC_PRECISION_RECOVERY And Doubled = X Then
            RatioClass = PROB_PRC_DIRECT
        End If

    'Evaluate from Log(X) - Log(2), or through the regularized lower
    'incomplete gamma function
        If RatioClass <> PROB_PRC_DIRECT Then
            If Not PROB_TryPositiveRatioTails( _
                0.5 * DegreesFreedom, _
                Log(X) - Log(2#), _
                Value, _
                Complement, _
                FailMsg) Then GoTo Fail_Num
        Else
            If Not PROB_TryGammaRoutedP( _
                0.5 * DegreesFreedom, _
                StandardX, _
                Value, _
                FailMsg) Then GoTo Fail_Num
        End If

    'Return the cumulative probability
        K_STATS_ChiSquare_Cumulative = Value

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function

'------------------------------------------------------------------------------
' FAIL - NUMERIC
'------------------------------------------------------------------------------
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_ChiSquare_Cumulative = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_ChiSquare_Cumulative: " & Err.Description
    'Return worksheet value error
        K_STATS_ChiSquare_Cumulative = CVErr(xlErrValue)
End Function

Public Function K_STATS_ChiSquare_Survival( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'==============================================================================
' K_STATS_ChiSquare_Survival
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the right-tail chi-square probability P(ChiSq > X).
'
' WHY THIS EXISTS
'   This is the p-value of a goodness-of-fit or likelihood-ratio statistic. It
'   cannot be recovered from the CDF: with 10 degrees of freedom at X = 200 the
'   right tail is 1.6139305337E-37, while 1 - CDF evaluates to exactly zero.
'
' WORKSHEET EQUIVALENT
'   CHISQ.DIST.RT(X, DegreesFreedom)
'
' INPUTS
'   X
'     Evaluation point.
'     For X <= 0, the survival probability is 1.
'
'   DegreesFreedom
'     Chi-square degrees of freedom.
'     Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double right-tail probability P(ChiSq > X).
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' ERROR POLICY
'   Degrees of freedom beyond PROB_CHI_MAX_DF are REJECTED with CVErr(xlErrNum);
'   see PROB_CHI_ValidateEnvelope.
'   - Invalid numeric domains return CVErr(xlErrNum).
'   - Non-convergence returns CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostic messages are written to Status.
'   - No MsgBox is raised.
'
' DEPENDENCIES
'   - PROB_TF_ValidateXAndDF
'   - PROB_CHI_ValidateEnvelope
'   - PROB_TryGammaRoutedQ
'   - PROB_SetStatus
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Value               As Double          'Survival probability
    Dim StandardX           As Double          'X / 2, as stored
    Dim Complement          As Double          'Lower tail from the recovery kernel, unused
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate chi-square inputs
        If Not PROB_TF_ValidateXAndDF( _
            X, _
            DegreesFreedom, _
            FailMsg, _
            "DegreesFreedom") Then GoTo Fail_Num

'------------------------------------------------------------------------------
' COMPUTE SURVIVAL PROBABILITY
'------------------------------------------------------------------------------
    'Return one for values outside the positive support
        If X <= 0# Then
            K_STATS_ChiSquare_Survival = 1#
            GoTo Return_Success
        End If

    'Enforce the chi-square envelope (the end of the measured range on the
    'incomplete-gamma path; the density is closed-form and carries its own
    'separate envelope). A clean CVErr beats a silent error.
        If Not PROB_CHI_ValidateEnvelope(DegreesFreedom, PROB_CHI_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

    'Store the standardized argument X / 2
        StandardX = 0.5 * X

    'A positive X whose half is stored as zero is evaluated from
    'Log(X) - Log(2); the kernel would read it as the support origin. The
    'survival has no precision dispatch, so every stored positive argument
    'goes to the regularized upper incomplete gamma function (#13)
        If PROB_ClassifyPositiveRatio(True, StandardX, 0#) _
            = PROB_PRC_HARD_UNDERFLOW Then
            If Not PROB_TryPositiveRatioTails( _
                0.5 * DegreesFreedom, _
                Log(X) - Log(2#), _
                Complement, _
                Value, _
                FailMsg) Then GoTo Fail_Num
        Else
            If Not PROB_TryGammaRoutedQ( _
                0.5 * DegreesFreedom, _
                StandardX, _
                Value, _
                FailMsg) Then GoTo Fail_Num
        End If

    'Return the survival probability
        K_STATS_ChiSquare_Survival = Value

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function

'------------------------------------------------------------------------------
' FAIL - NUMERIC
'------------------------------------------------------------------------------
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_ChiSquare_Survival = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_ChiSquare_Survival: " & Err.Description
    'Return worksheet value error
        K_STATS_ChiSquare_Survival = CVErr(xlErrValue)
End Function

Public Function K_STATS_ChiSquare_InverseCumulative( _
    ByVal Probability As Double, _
    ByVal DegreesFreedom As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'==============================================================================
' K_STATS_ChiSquare_InverseCumulative
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the inverse left-tail chi-square cumulative distribution function.
'
' WHY THIS EXISTS
'   Chi-square quantiles give critical values for goodness-of-fit and
'   likelihood-ratio tests and the endpoints of variance confidence intervals.
'
' WORKSHEET EQUIVALENT
'   CHISQ.INV(Probability, DegreesFreedom)
'
' INPUTS
'   Probability
'     Left-tail probability.
'     Must be strictly between 0 and 1.
'
'   DegreesFreedom
'     Chi-square degrees of freedom.
'     Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double quantile x such that P(ChiSq <= x) = Probability.
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_CHI_MAX_DF are REJECTED with CVErr(xlErrNum);
'   the inverse shares the forward cap (see PROB_CHI_ValidateEnvelope).
'   - Returns 2 * G, where G solves P(DegreesFreedom / 2, G) = Probability.
'     A small G is formed in log space together with the factor 2 (#14), so
'     a quantile whose half is below the Double range is not lost.
'   - The solver drives whichever of P and Q is the smaller onto its target, so
'     the upper tail does not dissolve into cancellation.
'
' ERROR POLICY
'   - Invalid numeric domains return CVErr(xlErrNum).
'   - Non-convergence returns CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostic messages are written to Status.
'   - No MsgBox is raised.
'
' DEPENDENCIES
'   - PROB_IsValidProbabilityOpen
'   - PROB_TF_ValidateDF
'   - PROB_CHI_ValidateEnvelope
'   - PROB_TryGammaInvPScaled
'   - PROB_SetStatus
'
' UPDATED
'   2026-11-14 - Quantile formed at the final scale (#14)
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ChiSquareQuantile   As Double          'Chi-square quantile, at the final scale
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate probability domain
        If Not PROB_IsValidProbabilityOpen(Probability) Then
            FailMsg = "Probability must be strictly between 0 and 1"
            GoTo Fail_Num
        End If

    'Validate the degree parameter and its half-degree kernel argument
        If Not PROB_TF_ValidateDF( _
            DegreesFreedom, "DegreesFreedom", FailMsg) Then
            GoTo Fail_Num
        End If

    'Enforce the chi-square envelope (the end of the measured range on the
    'incomplete-gamma path; the density is closed-form and carries its own
    'separate envelope). A clean CVErr beats a silent error.
        If Not PROB_CHI_ValidateEnvelope(DegreesFreedom, PROB_CHI_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' COMPUTE QUANTILE
'------------------------------------------------------------------------------
    'Invert the regularized lower incomplete gamma function at the final
    'scale, a factor of 2 (#14)
        If Not PROB_TryGammaInvPScaled( _
            Probability, _
            1# - Probability, _
            0.5 * DegreesFreedom, _
            2#, _
            "Chi-square quantile overflowed a Double", _
            ChiSquareQuantile, _
            FailMsg) Then GoTo Fail_Num

        K_STATS_ChiSquare_InverseCumulative = ChiSquareQuantile

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function

'------------------------------------------------------------------------------
' FAIL - NUMERIC
'------------------------------------------------------------------------------
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_ChiSquare_InverseCumulative = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_ChiSquare_InverseCumulative: " & Err.Description
    'Return worksheet value error
        K_STATS_ChiSquare_InverseCumulative = CVErr(xlErrValue)
End Function

'==============================================================================
' PUBLIC - F
'==============================================================================

Public Function K_STATS_F_Density( _
    ByVal X As Double, _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'------------------------------------------------------------------------------
'                             RETURN THE F DENSITY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the F probability density at X.
'
' WHY THIS EXISTS
'   The F density is used in variance-ratio likelihoods, ANOVA reference plots
'   and nested-model diagnostics. The logarithmic implementation supports
'   extreme degree ratios without forming X * DegreesFreedom1 / DegreesFreedom2.
'
' INPUTS
'   X
'     Evaluation point. Values below zero have density zero.
'
'   DegreesFreedom1
'     Positive numerator degrees of freedom.
'
'   DegreesFreedom2
'     Positive denominator degrees of freedom.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double density.
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_DENSITY_SHAPE_MAX are REJECTED. The density
'   carries its OWN envelope, separate from the F probability cap above, and
'   is not governed by PROB_F_MAX_DF.
'     - Returns zero below the support.
'     - At X = 0, returns #NUM! for DegreesFreedom1 < 2, one for
'       DegreesFreedom1 = 2, and zero for DegreesFreedom1 > 2.
'     - Forms the scaled ratio only through its logarithm.
'     - Uses separate positive- and negative-log-ratio forms to prevent
'       cancellation between large logarithmic terms.
'     - Mathematically valid exponential underflow returns zero.
'     - For a positive X the logarithmic form below answers. Where
'       PROB_PairRouteNeeded says it is not enough (a large logarithm, or
'       (DF1 + DF2) / 2 of PROB_PAIR_GATE_SHAPE_SMALL or more), or where it
'       failed, the density comes from PROB_TryFDensityPair, which carries
'       the Beta arguments and the deviances as pairs (#501, #513)
'
' ERROR POLICY
'   Invalid parameters, a density pole or density overflow return #NUM!.
'   Unexpected runtime errors return #VALUE!.
'   Diagnostics are written to Status.
'
' DEPENDENCIES
'   PROB_TF_ValidateXAndTwoDF
'   PROB_TF_LogOnePlusExp
'   PROB_Log1p
'   PROB_TryFDensityPair
'   PROB_PairRouteNeeded
'   PROB_TryBetaLogPdf
'   PROB_TryExp
'   PROB_SetStatus
'
' NOTES
'   Envelope and dependency documentation brought current
'
' WORKSHEET EQUIVALENT
'   F.DIST(X, DegreesFreedom1, DegreesFreedom2, FALSE)
'
' CALLED FROM
'   Worksheet formulas
'   M_STATS_PROBDIST_TEST
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HalfDF1             As Double          'DegreesFreedom1 divided by two
    Dim HalfDF2             As Double          'DegreesFreedom2 divided by two
    Dim LogRatio            As Double          'Log(X * DF1 / DF2)
    Dim LogOnePlusRatio     As Double          'Stable residual Log(1 + ratio)
    Dim ExpNegLogRatio      As Double          'Exp(-LogRatio)
    Dim Ratio               As Double          'The F ratio r when below one
    Dim U                   As Double          'Beta variate U = r / (1 + r)
    Dim V                   As Double          'Complement V = 1 / (1 + r)
    Dim LogU                As Double          'Log(U)
    Dim LogV                As Double          'Log(1 - U)
    Dim BetaLogPdf          As Double          'Stable Beta log-density at U
    Dim LogDensity          As Double          'Logarithm of the density
    Dim Density             As Double          'Returned density
    Dim FailMsg             As String          'Detailed failure message
    Dim KernelOK            As Boolean         'TRUE when the kernel returned the log-density

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate X and both degree parameters
        If Not PROB_TF_ValidateXAndTwoDF( _
            X, DegreesFreedom1, DegreesFreedom2, FailMsg) Then
            GoTo Fail_Num
        End If

    'Enforce the validated large-shape density envelope (measured to 1E20 in
    'benchmark/density_large_shape). A clean CVErr beats a silent inaccuracy.
        If DegreesFreedom1 > PROB_DENSITY_SHAPE_MAX Or _
           DegreesFreedom2 > PROB_DENSITY_SHAPE_MAX Then
            FailMsg = _
                "F degrees of freedom exceed the validated density accuracy " & _
                "envelope (both must be <= 1E20)"
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' HANDLE SUPPORT EDGES
'------------------------------------------------------------------------------
    'Return zero below the positive support
        If X < 0# Then
            K_STATS_F_Density = 0#
            GoTo Return_Success
        End If

    'Handle the origin, where the density is zero, one or unbounded
        If X = 0# Then
            If DegreesFreedom1 < 2# Then
                FailMsg = _
                    "F density is unbounded at X = 0 when " & _
                    "DegreesFreedom1 < 2"
                GoTo Fail_Num
            ElseIf DegreesFreedom1 = 2# Then
                K_STATS_F_Density = 1#
            Else
                K_STATS_F_Density = 0#
            End If

            GoTo Return_Success
        End If

'------------------------------------------------------------------------------
' COMPUTE LOG-DENSITY
'------------------------------------------------------------------------------
    'Form the half-degree parameters
        HalfDF1 = 0.5 * DegreesFreedom1
        HalfDF2 = 0.5 * DegreesFreedom2

    'Form the logarithm of the scaled F ratio without direct multiplication
        LogRatio = _
            Log(X) + _
            Log(DegreesFreedom1) - _
            Log(DegreesFreedom2)

    'Map to the Beta variate U = r / (1 + r) and its complement, with their logs,
    'choosing the branch that never forms a large or tiny 1 + r directly.
        If LogRatio >= 0# Then
            'Large ratio: work through 1 / r
            If Not PROB_TryExp(-LogRatio, ExpNegLogRatio) Then
                ExpNegLogRatio = 0#
            End If

            LogOnePlusRatio = PROB_Log1p(ExpNegLogRatio)        'Log(1 + 1 / r)
            U = 1# / (1# + ExpNegLogRatio)                      'U = r / (1 + r)
            V = ExpNegLogRatio / (1# + ExpNegLogRatio)          'V = 1 / (1 + r)
            LogU = -LogOnePlusRatio
            LogV = -LogRatio - LogOnePlusRatio

    'Use the direct softplus form when LogRatio is negative
        Else
            'Small ratio: form r directly
            If Not PROB_TryExp(LogRatio, Ratio) Then
                Ratio = 0#
            End If

            LogOnePlusRatio = PROB_TF_LogOnePlusExp(LogRatio)   'Log(1 + r)
            U = Ratio / (1# + Ratio)                            'U = r / (1 + r)
            V = 1# / (1# + Ratio)                               'V = 1 / (1 + r)
            LogU = LogRatio - LogOnePlusRatio
            LogV = -LogOnePlusRatio
        End If


    'Stable Beta log-density (shared kernel) plus the change-of-variable Jacobian.
    'Log(dU/dX) = LogU + LogV - Log(X); the -Log(U) - Log(V) inside the kernel
    'cancels the added LogU + LogV, leaving the exact F log-density. U and V are
    'both passed: even when U rounds to 1 the kernel keeps the true complement,
    'and underflow is decided only after the full log-density is assembled.
        KernelOK = PROB_TryBetaLogPdf( _
            U, V, HalfDF1, HalfDF2, LogU, LogV, BetaLogPdf, FailMsg)
        If KernelOK Then LogDensity = BetaLogPdf + LogU + LogV - Log(X)

    'Take the density from the pair deviances (#501) where the logarithm or the
    'degrees of freedom are large enough for the kernel to lose digits, or where
    'it failed (#513)
        If (Not KernelOK) Or PROB_PairRouteNeeded(LogDensity, _
            0.5 * (DegreesFreedom1 + DegreesFreedom2), PROB_PAIR_GATE_SHAPE_SMALL) Then
            If PROB_TryFDensityPair(X, DegreesFreedom1, DegreesFreedom2, Density) Then
                K_STATS_F_Density = Density
                GoTo Return_Success
            End If
        End If
        If Not KernelOK Then GoTo Fail_Num

'------------------------------------------------------------------------------
' EXPONENTIATE
'------------------------------------------------------------------------------
    'Exponentiate the log-density; far-tail underflow is a valid zero
        If Not PROB_TryExp(LogDensity, Density) Then
            FailMsg = "F density overflowed a Double"
            GoTo Fail_Num
        End If

    'Return the density
        K_STATS_F_Density = Density

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_F_Density = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_F_Density: " & Err.Description
    'Return worksheet value error
        K_STATS_F_Density = CVErr(xlErrValue)

End Function

Public Function K_STATS_F_Cumulative( _
    ByVal X As Double, _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'------------------------------------------------------------------------------
'                     RETURN THE F CUMULATIVE PROBABILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the left-tail F cumulative probability P(F <= X).
'
' WHY THIS EXISTS
'   F cumulative probabilities support ANOVA, nested-model comparison and
'   variance-ratio testing. Both incomplete-beta arguments are formed directly
'   so extreme degree ratios do not overflow and the complement is not recovered
'   through subtraction.
'
' INPUTS
'   X
'     Evaluation point. Values at or below zero return zero.
'
'   DegreesFreedom1
'     Positive numerator degrees of freedom.
'
'   DegreesFreedom2
'     Positive denominator degrees of freedom.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double cumulative probability.
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_F_MAX_DF are REJECTED with CVErr(xlErrNum)
'   rather than answered inaccurately. That cap is measured, not assumed, and
'   it has moved as measurement improved; see PROB_F_ValidateEnvelope for the
'   current value and its evidence.
'   - Returns zero for X <= 0.
'   - Forms the beta pair from Log(X * DegreesFreedom1 / DegreesFreedom2).
'   - Evaluates I_BetaX(DF1 / 2, DF2 / 2).
'   - For a small upper tail, K_STATS_F_Survival should be used directly.
'   - At large degrees of freedom the probability comes first from
'     PROB_TryFBetaPair, which forms the two beta arguments as pairs of
'     Doubles (#495); where that route does not apply, from the steps above
'
' ERROR POLICY
'   - Invalid parameters or non-convergence return #NUM!.
'   - Unexpected runtime errors return #VALUE!.
'   - Diagnostics are written to Status.
'
' DEPENDENCIES
'   - PROB_TF_ValidateXAndTwoDF
'   - PROB_F_ValidateEnvelope
'   - PROB_TF_LogisticPair
'   - PROB_TryBetaRegularized
'   - PROB_TryFBetaPair
'   - PROB_SetStatus
'
' NOTES
'   None
'
' WORKSHEET EQUIVALENT
'   F.DIST(X, DegreesFreedom1, DegreesFreedom2, TRUE)
'
' CALLED FROM
'   - Worksheet formulas
'   - M_STATS_PROBDIST_TEST
'
' UPDATED
'   2026-11-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogRatio            As Double          'Log(X * DF1 / DF2)
    Dim BetaX               As Double          'Ratio divided by one plus ratio
    Dim BetaY               As Double          'Complementary beta argument
    Dim Value               As Double          'Cumulative probability
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate X and both degree parameters
        If Not PROB_TF_ValidateXAndTwoDF( _
            X, DegreesFreedom1, DegreesFreedom2, FailMsg) Then
            GoTo Fail_Num
        End If
    'Enforce the measured F accuracy envelope (incomplete-beta path only; density
    'is closed-form and carries its own separate envelope). A clean CVErr beats a
    'silent, unmeasured error.
        If Not PROB_F_ValidateEnvelope( _
            DegreesFreedom1, DegreesFreedom2, _
            PROB_F_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' HANDLE SUPPORT EDGE
'------------------------------------------------------------------------------
    'Return zero outside the positive support
        If X <= 0# Then
            K_STATS_F_Cumulative = 0#
            GoTo Return_Success
        End If

'------------------------------------------------------------------------------
' TAKE THE PAIR ROUTE AT LARGE DEGREES OF FREEDOM
'------------------------------------------------------------------------------
    'Form the two beta arguments as pairs where the shapes multiply their
    'rounding (#495); elsewhere the logarithmic form below answers
        If PROB_TryFBetaPair( _
            X, DegreesFreedom1, DegreesFreedom2, False, Value) Then
            K_STATS_F_Cumulative = Value
            GoTo Return_Success
        End If

'------------------------------------------------------------------------------
' FORM BETA ARGUMENTS
'------------------------------------------------------------------------------
    'Form the log-ratio without direct multiplication or division
        LogRatio = _
            Log(X) + _
            Log(DegreesFreedom1) - _
            Log(DegreesFreedom2)
    'Form both complementary beta arguments from the same log-ratio
        PROB_TF_LogisticPair LogRatio, BetaX, BetaY

'------------------------------------------------------------------------------
' COMPUTE CUMULATIVE PROBABILITY
'------------------------------------------------------------------------------
    'Evaluate the regularized incomplete beta function
        If Not PROB_TryBetaRegularized( _
            BetaX, _
            BetaY, _
            0.5 * DegreesFreedom1, _
            0.5 * DegreesFreedom2, _
            Value, _
            FailMsg) Then
            GoTo Fail_Num
        End If
    'Return the cumulative probability
        K_STATS_F_Cumulative = Value

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_F_Cumulative = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_F_Cumulative: " & Err.Description
    'Return worksheet value error
        K_STATS_F_Cumulative = CVErr(xlErrValue)

End Function

Public Function K_STATS_F_Survival( _
    ByVal X As Double, _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'------------------------------------------------------------------------------
'                      RETURN THE F SURVIVAL PROBABILITY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the right-tail F probability P(F > X).
'
' WHY THIS EXISTS
'   This is the one-sided p-value of an ANOVA or nested-model F statistic. It is
'   evaluated as the reflected incomplete beta and therefore retains a small
'   right tail that would be lost in the subtraction 1 - CDF.
'
' INPUTS
'   X
'     Evaluation point. Values at or below zero return one.
'
'   DegreesFreedom1
'     Positive numerator degrees of freedom.
'
'   DegreesFreedom2
'     Positive denominator degrees of freedom.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double survival probability.
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_F_MAX_DF are REJECTED with CVErr(xlErrNum);
'   see PROB_F_ValidateEnvelope for the current value and its evidence.
'   - Returns one for X <= 0.
'   - Forms the beta pair from Log(X * DegreesFreedom1 / DegreesFreedom2).
'   - Evaluates the reflected beta I_BetaY(DF2 / 2, DF1 / 2).
'   - At large degrees of freedom the probability comes first from
'     PROB_TryFBetaPair, which forms the two beta arguments as pairs of
'     Doubles (#495); where that route does not apply, from the steps above
'
' ERROR POLICY
'   - Invalid parameters or non-convergence return #NUM!.
'   - Unexpected runtime errors return #VALUE!.
'   - Diagnostics are written to Status.
'
' DEPENDENCIES
'   - PROB_TF_ValidateXAndTwoDF
'   - PROB_F_ValidateEnvelope
'   - PROB_TF_LogisticPair
'   - PROB_TryBetaRegularized
'   - PROB_TryFBetaPair
'   - PROB_SetStatus
'
' NOTES
'   None
'
' WORKSHEET EQUIVALENT
'   F.DIST.RT(X, DegreesFreedom1, DegreesFreedom2)
'
' CALLED FROM
'   - Worksheet formulas
'   - M_STATS_PROBDIST_TEST
'
' UPDATED
'   2026-11-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogRatio            As Double          'Log(X * DF1 / DF2)
    Dim BetaX               As Double          'Ratio divided by one plus ratio
    Dim BetaY               As Double          'Complementary beta argument
    Dim Value               As Double          'Survival probability
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate X and both degree parameters
        If Not PROB_TF_ValidateXAndTwoDF( _
            X, DegreesFreedom1, DegreesFreedom2, FailMsg) Then
            GoTo Fail_Num
        End If
    'Enforce the measured F accuracy envelope (incomplete-beta path only; density
    'is closed-form and carries its own separate envelope). A clean CVErr beats a
    'silent, unmeasured error.
        If Not PROB_F_ValidateEnvelope( _
            DegreesFreedom1, DegreesFreedom2, _
            PROB_F_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' HANDLE SUPPORT EDGE
'------------------------------------------------------------------------------
    'Return one outside the positive support
        If X <= 0# Then
            K_STATS_F_Survival = 1#
            GoTo Return_Success
        End If

'------------------------------------------------------------------------------
' TAKE THE PAIR ROUTE AT LARGE DEGREES OF FREEDOM
'------------------------------------------------------------------------------
    'Form the two beta arguments as pairs where the shapes multiply their
    'rounding (#495); elsewhere the logarithmic form below answers
        If PROB_TryFBetaPair( _
            X, DegreesFreedom1, DegreesFreedom2, True, Value) Then
            K_STATS_F_Survival = Value
            GoTo Return_Success
        End If

'------------------------------------------------------------------------------
' FORM BETA ARGUMENTS
'------------------------------------------------------------------------------
    'Form the log-ratio without direct multiplication or division
        LogRatio = _
            Log(X) + _
            Log(DegreesFreedom1) - _
            Log(DegreesFreedom2)
    'Form both complementary beta arguments from the same log-ratio
        PROB_TF_LogisticPair LogRatio, BetaX, BetaY

'------------------------------------------------------------------------------
' COMPUTE SURVIVAL PROBABILITY
'------------------------------------------------------------------------------
    'Evaluate the reflected regularized incomplete beta function
        If Not PROB_TryBetaRegularized( _
            BetaY, _
            BetaX, _
            0.5 * DegreesFreedom2, _
            0.5 * DegreesFreedom1, _
            Value, _
            FailMsg) Then
            GoTo Fail_Num
        End If
    'Return the survival probability
        K_STATS_F_Survival = Value

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_F_Survival = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_F_Survival: " & Err.Description
    'Return worksheet value error
        K_STATS_F_Survival = CVErr(xlErrValue)

End Function

Public Function K_STATS_F_InverseCumulative( _
    ByVal Probability As Double, _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    Optional ByRef Status As String = "") _
    As Variant
'
'==============================================================================
' K_STATS_F_InverseCumulative
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the inverse left-tail F cumulative distribution function.
'
' WHY THIS EXISTS
'   F quantiles give the critical values of ANOVA and nested-model tests.
'
' WORKSHEET EQUIVALENT
'   F.INV(Probability, DegreesFreedom1, DegreesFreedom2)
'
' INPUTS
'   Probability
'     Left-tail probability.
'     Must be strictly between 0 and 1.
'
'   DegreesFreedom1
'     Numerator degrees of freedom. Must be strictly positive.
'
'   DegreesFreedom2
'     Denominator degrees of freedom. Must be strictly positive.
'
'   Status
'     Optional ByRef diagnostic message.
'
' RETURNS
'   Variant
'     Success => Double quantile x such that P(F <= x) = Probability.
'     Failure => CVErr(xlErrNum) or CVErr(xlErrValue).
'
' BEHAVIOR
'   Degrees of freedom beyond PROB_F_MAX_DF are REJECTED with CVErr(xlErrNum).
'   The inverse shares the forward cap: benchmark/inverse_probe found no
'   refusals across the forward domain, including the unbalanced ratios that
'   had been assumed to fail. Unbalanced and large-df rows lost relative
'   accuracy until #35.
'   - Inverts the incomplete beta, then maps back with x = (df2/df1) * (Y / Z),
'     where Y and Z are the beta root and its complement as returned by the
'     solver. The solver solves for the member of the pair below 1/2 and
'     forms the other as 1 - U, exact as a pair where the reconstruction of
'     #35 answers, so the Y / Z ratio
'     keeps its relative accuracy in both tails: with df1 = df2 = 0.5 and
'     Probability = 1 - 1E-9 the quantile is 8.46E+34 to 14 digits.
'
' ERROR POLICY
'   - Invalid numeric domains return CVErr(xlErrNum).
'   - Non-convergence returns CVErr(xlErrNum).
'   - A quantile that overflows a Double returns CVErr(xlErrNum).
'   - Unexpected runtime errors return CVErr(xlErrValue).
'   - Detailed diagnostic messages are written to Status.
'   - No MsgBox is raised.
'
' DEPENDENCIES
'   - PROB_IsValidProbabilityOpen
'   - PROB_TF_ValidateTwoDF
'   - PROB_F_ValidateEnvelope
'   - PROB_TryBetaInvRegularized
'   - PROB_TryExp
'   - PROB_SetStatus
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BetaX               As Double          'Beta root
    Dim BetaY               As Double          'Complement of the beta root
    Dim LogQuantile         As Double          'Log of the F quantile
    Dim Quantile            As Double          'F quantile
    Dim FailMsg             As String          'Detailed failure message

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route unexpected runtime errors to the error handler
        On Error GoTo Err_Handler
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Initialize the failure message buffer
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Validate probability domain
        If Not PROB_IsValidProbabilityOpen(Probability) Then
            FailMsg = "Probability must be strictly between 0 and 1"
            GoTo Fail_Num
        End If

    'Validate both degree parameters and their half-degree kernel arguments
        If Not PROB_TF_ValidateTwoDF( _
            DegreesFreedom1, DegreesFreedom2, FailMsg) Then
            GoTo Fail_Num
        End If

    'Enforce the measured F accuracy envelope (incomplete-beta path only).
        If Not PROB_F_ValidateEnvelope( _
            DegreesFreedom1, DegreesFreedom2, _
            PROB_F_MAX_DF, FailMsg) Then
            GoTo Fail_Num
        End If

'------------------------------------------------------------------------------
' COMPUTE QUANTILE
'------------------------------------------------------------------------------
    'Invert the regularized incomplete beta function
        If Not PROB_TryBetaInvRegularized( _
            Probability, _
            1# - Probability, _
            0.5 * DegreesFreedom1, _
            0.5 * DegreesFreedom2, _
            BetaX, _
            BetaY, _
            FailMsg) Then GoTo Fail_Num

    'Reject a quantile at the upper edge of the support
        If BetaY <= 0# Then
            FailMsg = "F quantile overflowed a Double at Probability = " & Probability
            GoTo Fail_Num
        End If

    'Map the beta root back in the log domain, so neither the degrees-of-
    'freedom ratio nor the beta-root ratio can overflow as an intermediate.
        If BetaX <= 0# Then
            K_STATS_F_InverseCumulative = 0#
            GoTo Return_Success
        End If

        LogQuantile = _
            Log(DegreesFreedom2) - Log(DegreesFreedom1) + _
            Log(BetaX) - Log(BetaY)

        If Not PROB_TryExp(LogQuantile, Quantile) Then
            FailMsg = "F quantile overflowed a Double at Probability = " & Probability
            GoTo Fail_Num
        End If

        K_STATS_F_InverseCumulative = Quantile

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
Return_Success:
    'Clear diagnostic status
        PROB_SetStatus Status, vbNullString
    'Exit before failure and error-handler blocks
        Exit Function

'------------------------------------------------------------------------------
' FAIL - NUMERIC
'------------------------------------------------------------------------------
Fail_Num:
    'Write diagnostics
        PROB_SetStatus Status, FailMsg
    'Return worksheet numeric error
        K_STATS_F_InverseCumulative = CVErr(xlErrNum)
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Write unexpected runtime errors to diagnostics
        PROB_SetStatus Status, "Unexpected error in K_STATS_F_InverseCumulative: " & Err.Description
    'Return worksheet value error
        K_STATS_F_InverseCumulative = CVErr(xlErrValue)
End Function

'==============================================================================
' PRIVATE STUDENT T KERNELS
'==============================================================================

Private Function PROB_TryStudentTPDF( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryStudentTPDF
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates the Student t density kernel.
'
' INPUTS
'   X                Finite evaluation point.
'   DegreesFreedom   Supported positive degrees of freedom.
'
' OUTPUTS
'   Result    Density value on success.
'   FailMsg   Detailed numerical failure message on failure.
'
' RETURNS
'   Boolean
'     True  => Result contains a valid density.
'     False => The logarithmic ratio or final exponential could not be resolved.
'
' NUMERICAL METHOD
'   Uses the logarithmic density:
'
'     LogGamma((DF + 1) / 2) - LogGamma(DF / 2)
'       - 0.5 Log(DF * Pi)
'       - 0.5 (DF + 1) Log(1 + X ^ 2 / DF).
'
'   The log-gamma difference and square ratio are evaluated by dedicated stable
'   helpers. The routine never squares X directly.
'
' ERROR POLICY
'   - Predictable numerical failure is reported through False and FailMsg.
'   - Valid density underflow returns zero and True.
'
' DEPENDENCIES
'   - PROB_TF_TryLogOnePlusSquareRatio
'   - PROB_LogGammaHalfDiff
'   - PROB_TryExp
'   - PROB_PI
'
' CALLED FROM
'   - K_STATS_StudentT_Density
'   - PROB_TryStudentTInvTail
'   - PROB_TF_TryStudentTCentralMass
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogOnePlusRatio     As Double          'Log(1 + X squared / DF)
    Dim LogDensity          As Double          'Logarithm of the density

'------------------------------------------------------------------------------
' INITIALIZE OUTPUTS
'------------------------------------------------------------------------------
    'Clear outputs before attempting the calculation
        Result = 0#
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' FORM LOG-DENSITY
'------------------------------------------------------------------------------
    'Evaluate the stable logarithmic square-ratio term
        If Not PROB_TF_TryLogOnePlusSquareRatio( _
            Abs(X), DegreesFreedom, LogOnePlusRatio) Then
            FailMsg = "Student t square ratio could not be represented"
            Exit Function
        End If

    'Assemble the logarithmic density
        LogDensity = _
            PROB_LogGammaHalfDiff(0.5 * DegreesFreedom) - _
            0.5 * (Log(DegreesFreedom) + Log(PROB_PI)) - _
            0.5 * (DegreesFreedom + 1#) * LogOnePlusRatio

'------------------------------------------------------------------------------
' EXPONENTIATE
'------------------------------------------------------------------------------
    'Exponentiate; valid far-tail underflow returns zero
        If Not PROB_TryExp(LogDensity, Result) Then
            FailMsg = "Student t density overflowed a Double"
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report a valid density
        PROB_TryStudentTPDF = True
End Function

Private Function PROB_TryStudentTTail( _
    ByVal AbsX As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'------------------------------------------------------------------------------
'                             STUDENT T UPPER TAIL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Student t right-tail probability at a non-negative argument
'
' WHY THIS EXISTS
'   The cumulative, the survival and the inverse all need the small tail
'   P(T > AbsX) computed directly, so that none of them forms it as one minus
'   a probability near one
'
' INPUTS
'   AbsX
'     Absolute evaluation point; must be non-negative
'
'   DegreesFreedom
'     Supported positive degrees of freedom
'
'   Result
'     Receives the right-tail probability P(T > AbsX)
'
'   FailMsg
'     Receives the detailed numerical failure message on failure
'
' RETURNS
'   Boolean
'     True  => Result contains a valid probability
'     False => A beta argument or special-function evaluation failed
'
' BEHAVIOR
'   The first case that applies answers:
'     - AbsX = 0: returns one half exactly
'     - Tiny AbsX: uses a local central-mass expansion
'     - DF = 1: uses stable central and reciprocal arctangent forms
'     - DF = 2: uses algebraic forms that avoid an overflowing square
'     - DF >= PROB_T_LDF_MIN_DF and AbsX <= PROB_T_LDF_MAX_ABS_T: the order-5
'       large-df expansion (#34)
'     - DF >= PROB_T_LDF_MIN_DF above that: the incomplete beta with its
'       small argument formed directly (#213)
'     - DF < PROB_T_LDF_MIN_DF and AbsX <= PROB_T_NEAR_ONE_BELOW_MAX_ABS_T:
'       the same form, where PROB_TryBetaLowerNearOne serves it (#365)
'     - DF < PROB_T_LDF_MIN_DF above that: the incomplete beta with its
'       arguments, its prefactor and its fraction as pairs of Doubles, where
'       PROB_TryStudentTTailPair serves it (#365)
'     - Otherwise: one half of the regularized incomplete beta
'
' ERROR POLICY
'   - Predictable numerical failure is reported through False and FailMsg
'   - A mathematically valid far-tail underflow returns zero and True
'   - No error handler is installed: the procedure raises nothing of its own
'
' DEPENDENCIES
'   - PROB_TF_TryStudentTCentralMass
'   - PROB_TF_StudentTLargeDFTail
'   - PROB_TF_TrySquareRatioPair
'   - PROB_TryBetaRegularized
'   - PROB_TryBetaLowerNearOne
'   - PROB_TryStudentTTailPair
'   - PROB_TryDivide
'   - PROB_PI
'
' NOTES
'   None
'
' CALLED FROM
'   - K_STATS_StudentT_Cumulative
'   - K_STATS_StudentT_Survival
'   - PROB_TryStudentTInvTail
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim S                   As Double          'Auxiliary square-root term
    Dim NearOneMaxAbsT      As Double          'Largest AbsX squared directly at this df
    Dim InverseX            As Double          'Reciprocal absolute argument
    Dim BetaX               As Double          'Incomplete-beta left argument
    Dim BetaY               As Double          'Incomplete-beta complement
    Dim Ibeta               As Double          'Regularized incomplete beta
    Dim CentralMass         As Double          'Probability mass from zero to AbsX

'------------------------------------------------------------------------------
' INITIALIZE OUTPUTS
'------------------------------------------------------------------------------
    'Clear outputs before attempting the calculation
        Result = 0#
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' HANDLE THE CENTER
'------------------------------------------------------------------------------
    'Return the exact symmetric tail at zero
        If AbsX = 0# Then
            Result = 0.5
            PROB_TryStudentTTail = True
            Exit Function
        End If
    'Use the local expansion when it is accurate enough
        If PROB_TF_TryStudentTCentralMass( _
            AbsX, DegreesFreedom, CentralMass, FailMsg) Then
            If CentralMass >= 0# Then
                Result = 0.5 - CentralMass
                If Result < 0# Then Result = 0#
                PROB_TryStudentTTail = True
                Exit Function
            End If
        ElseIf Len(FailMsg) > 0 Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' CAUCHY CLOSED FORM
'------------------------------------------------------------------------------
    'Use the central arctangent form near zero and the reciprocal arctangent
    'form in the far tail
        If DegreesFreedom = 1# Then
            If AbsX <= 1# Then
                Result = 0.5 - Atn(AbsX) / PROB_PI
            Else
                If Not PROB_TryDivide(1#, AbsX, InverseX) Then
                    Result = 0#
                Else
                    Result = Atn(InverseX) / PROB_PI
                End If
            End If
            PROB_TryStudentTTail = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' TWO-DEGREE CLOSED FORM
'------------------------------------------------------------------------------
    'Use the direct form while the square is harmless, and scale by the
    'reciprocal in the far tail so AbsX squared is never formed
        If DegreesFreedom = 2# Then
            If AbsX <= 1# Then
                S = Sqr(2# + AbsX * AbsX)
                Result = 1# / (S * (S + AbsX))
            Else
                InverseX = 1# / AbsX
                S = Sqr(1# + 2# * InverseX * InverseX)
                Result = InverseX * InverseX / (S * (S + 1#))
            End If
            PROB_TryStudentTTail = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' GENERAL INCOMPLETE-BETA BRANCH
'------------------------------------------------------------------------------
    'Use the large-df expansion near the body, where the incomplete-beta
    'continued fraction loses accuracy in binary64 (#34)
        If DegreesFreedom >= PROB_T_LDF_MIN_DF And AbsX <= PROB_T_LDF_MAX_ABS_T Then
            Result = PROB_TF_StudentTLargeDFTail(AbsX, DegreesFreedom)
            PROB_TryStudentTTail = True
            Exit Function
        End If
    'Above the expansion's range at large df the beta argument is within
    '1E-5 of one, and the continued fraction at a rounded argument loses up
    'to 8E-10 relative there (#213). Form the small member directly - the
    'square is harmless at this size - and let the fraction take its
    'complement as an exact pair. Below that df the same loss reaches
    '3.2E-12 (#365), and the same form answers up to a smaller AbsX: beyond
    'it the final exponential sets the error, and the pair route below
    'answers. Where a route declines, the general route answers as before
        If DegreesFreedom >= PROB_T_LDF_MIN_DF Then
            NearOneMaxAbsT = PROB_T_NEAR_ONE_MAX_ABS_T
        Else
            NearOneMaxAbsT = PROB_T_NEAR_ONE_BELOW_MAX_ABS_T
        End If
        If AbsX <= NearOneMaxAbsT Then
            BetaY = AbsX * AbsX
            BetaY = BetaY / (DegreesFreedom + BetaY)
            If PROB_TryBetaLowerNearOne(BetaY, 0.5 * DegreesFreedom, 0.5, Ibeta) Then
                Result = 0.5 * Ibeta
                PROB_TryStudentTTail = True
                Exit Function
            End If
        End If
    'Beyond that AbsX below that df the logarithm of the prefactor, of the
    'size of AbsX squared over two, loses the last digits in one Double.
    'Carry the two beta arguments, that logarithm and the fraction as pairs
    '(#365)
        If DegreesFreedom < PROB_T_LDF_MIN_DF And AbsX > PROB_T_NEAR_ONE_BELOW_MAX_ABS_T Then
            If PROB_TryStudentTTailPair(AbsX, DegreesFreedom, Result) Then
                PROB_TryStudentTTail = True
                Exit Function
            End If
            Result = 0#
        End If
    'Form DF / (DF + X squared) and its complement without squaring X
        If Not PROB_TF_TrySquareRatioPair( _
            AbsX, DegreesFreedom, BetaX, BetaY) Then
            FailMsg = "Student t beta arguments could not be represented"
            Exit Function
        End If
    'Evaluate the regularized incomplete beta transformation
        If Not PROB_TryBetaRegularized( _
            BetaX, _
            BetaY, _
            0.5 * DegreesFreedom, _
            0.5, _
            Ibeta, _
            FailMsg) Then
            Exit Function
        End If
    'Convert the beta result into the one-sided Student t tail
        Result = 0.5 * Ibeta

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report a valid probability
        PROB_TryStudentTTail = True

End Function

Private Function PROB_TF_StudentTLargeDFTail( _
    ByVal AbsX As Double, _
    ByVal DegreesFreedom As Double) _
    As Double
'
'==============================================================================
' PROB_TF_StudentTLargeDFTail
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Student t upper tail at AbsX for large DegreesFreedom, from the
'   order-5 large-df expansion, to full relative precision.
'
' WHY THIS EXISTS
'   From DegreesFreedom of about 1E5, the measured onset, the incomplete-beta
'   continued fraction rounds faster than it converges in binary64, and the
'   tail loses accuracy up to about 1E-9 relative (#34). PROB_T_LDF_MIN_DF
'   starts the expansion there. The expansion
'
'       S(t; df) = Q(t) + phi(t) * Sum(k = 1..5) g_k(t) / df ^ k
'
'   was derived symbolically and validated in
'   benchmark/student_t_large_df_study. It needs Q(t) to full relative
'   precision, which the repaired normal kernel PROB_NormalUpperTail gives (#72).
'
' METHOD
'   g_k(t) = t * P_k(U) with U = t ^ 2. Each P_k is evaluated by Horner in U,
'   the sum over k by Horner in W = 1 / DegreesFreedom, and the correction is
'   added to Q(AbsX). Every statement follows the order of the binary64 model in
'   production_route_model.py, which PRODUCTION_PREREGISTRATION.md froze before
'   this code was written. Do not reassociate.
'
' ACCURACY
'   Not stated here. The model's measurement and the predictions for every
'   affected public function are in benchmark/student_t_large_df_study;
'   contracts are in benchmark/accuracy_contracts.csv.
'
' PRECONDITION
'   DegreesFreedom >= PROB_T_LDF_MIN_DF and 0 < AbsX <= PROB_T_LDF_MAX_ABS_T.
'   The caller dispatches on that predicate.
'
' UPDATED
'   2026-11-06 - New (#34).
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim U                   As Double          'AbsX squared
    Dim W                   As Double          'Reciprocal degrees of freedom
    Dim Horner              As Double          'P_k accumulator
    Dim Series              As Double          'Sum of P_k(U) * W ^ k
    Dim Correction          As Double          'phi(AbsX) * AbsX * Series

'------------------------------------------------------------------------------
' EVALUATE THE SERIES
'------------------------------------------------------------------------------
        U = AbsX * AbsX
        W = 1# / DegreesFreedom

    'Order 5: P5(U) by Horner in U
        Horner = PROB_T_LDF_G5_9
        Horner = Horner * U + PROB_T_LDF_G5_8
        Horner = Horner * U + PROB_T_LDF_G5_7
        Horner = Horner * U + PROB_T_LDF_G5_6
        Horner = Horner * U + PROB_T_LDF_G5_5
        Horner = Horner * U + PROB_T_LDF_G5_4
        Horner = Horner * U + PROB_T_LDF_G5_3
        Horner = Horner * U + PROB_T_LDF_G5_2
        Horner = Horner * U + PROB_T_LDF_G5_1
        Horner = Horner * U + PROB_T_LDF_G5_0
        Series = Horner

    'Order 4: P4(U) by Horner in U
        Horner = PROB_T_LDF_G4_7
        Horner = Horner * U + PROB_T_LDF_G4_6
        Horner = Horner * U + PROB_T_LDF_G4_5
        Horner = Horner * U + PROB_T_LDF_G4_4
        Horner = Horner * U + PROB_T_LDF_G4_3
        Horner = Horner * U + PROB_T_LDF_G4_2
        Horner = Horner * U + PROB_T_LDF_G4_1
        Horner = Horner * U + PROB_T_LDF_G4_0
        Series = Series * W + Horner

    'Order 3: P3(U) by Horner in U
        Horner = PROB_T_LDF_G3_5
        Horner = Horner * U + PROB_T_LDF_G3_4
        Horner = Horner * U + PROB_T_LDF_G3_3
        Horner = Horner * U + PROB_T_LDF_G3_2
        Horner = Horner * U + PROB_T_LDF_G3_1
        Horner = Horner * U + PROB_T_LDF_G3_0
        Series = Series * W + Horner

    'Order 2: P2(U) by Horner in U
        Horner = PROB_T_LDF_G2_3
        Horner = Horner * U + PROB_T_LDF_G2_2
        Horner = Horner * U + PROB_T_LDF_G2_1
        Horner = Horner * U + PROB_T_LDF_G2_0
        Series = Series * W + Horner

    'Order 1: P1(U) by Horner in U
        Horner = PROB_T_LDF_G1_1
        Horner = Horner * U + PROB_T_LDF_G1_0
        Series = Series * W + Horner

        Series = Series * W

'------------------------------------------------------------------------------
' ADD THE CORRECTION TO THE NORMAL TAIL
'------------------------------------------------------------------------------
        Correction = AbsX * Series
        Correction = PROB_T_INV_SQRT_TWO_PI * PROB_ExpNegHalfSquare(AbsX) * Correction
        PROB_TF_StudentTLargeDFTail = PROB_NormalUpperTail(AbsX) + Correction
End Function

Private Function PROB_TryStudentTInvTail( _
    ByVal Tail As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TryStudentTInvTail
'------------------------------------------------------------------------------
' PURPOSE
'   Solves P(T > X) = Tail for the non-negative Student t quantile X.
'
' INPUTS
'   Tail              Right-tail probability in the interval (0, 0.5].
'   DegreesFreedom    Supported positive degrees of freedom.
'
' OUTPUTS
'   Result    Non-negative quantile on success.
'   FailMsg   Detailed numerical failure message on failure.
'
' RETURNS
'   Boolean
'     True  => Result contains a valid quantile.
'     False => The quantile overflowed, a kernel failed or iteration did not
'              converge.
'
' NUMERICAL METHOD
'   - DF = 1: exact Cauchy inverse with a guarded reciprocal.
'   - DF = 2: exact logarithmic closed form.
'   - DF < 0.5: direct incomplete-beta inversion.
'   - General DF: Cornish-Fisher seed followed by safeguarded Newton iteration.
'   - The bracket midpoint uses Low + 0.5 * (High - Low), avoiding overflow in
'     Low + High.
'   - No artificial quantile cap is imposed. Guarded arithmetic detects the
'     actual Double boundary.
'
' ERROR POLICY
'   - Predictable numerical failure is reported through False and FailMsg.
'   - Non-convergence never returns a partial answer.
'
' DEPENDENCIES
'   - PROB_NormalInvCDFRaw
'   - PROB_TryStudentTTail
'   - PROB_TryStudentTPDF
'   - PROB_TF_TryStudentTInvTailSmallDF
'   - PROB_TryMultiply
'   - PROB_TryDivide
'   - PROB_TryAdd
'   - PROB_TryExp
'   - PROB_Log1p
'   - PROB_IsFinite
'   - PROB_EPS
'   - PROB_PI
'
' CALLED FROM
'   - K_STATS_StudentT_InverseCumulative
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Z                   As Double          'Upper-tail standard-normal seed
    Dim Z2                  As Double          'Squared normal seed
    Dim X                   As Double          'Current iterate
    Dim XNew                As Double          'Candidate next iterate
    Dim Low                 As Double          'Lower quantile bracket
    Dim High                As Double          'Upper quantile bracket
    Dim HasHigh             As Boolean         'Whether an upper bracket exists
    Dim TailAtX             As Double          'Computed tail at current iterate
    Dim Residual            As Double          'Computed tail minus target tail
    Dim Density             As Double          'Student t density at current iterate
    Dim NewtonStep          As Double          'Residual divided by density
    Dim TanValue            As Double          'Cauchy tangent denominator
    Dim Numerator           As Double          'DF = 2 closed-form numerator
    Dim LogQuantile         As Double          'Logarithm of a closed-form quantile
    Dim Converged           As Boolean         'Iteration convergence flag
    Dim IterIdx             As Long            'Iteration counter
    Dim PolishIdx           As Long            'Polish step counter

'------------------------------------------------------------------------------
' INITIALIZE OUTPUTS
'------------------------------------------------------------------------------
    'Clear outputs before attempting the calculation
        Result = 0#
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' HANDLE THE MEDIAN
'------------------------------------------------------------------------------
    'Return zero for a tail at or above one half
        If Tail >= 0.5 Then
            Result = 0#
            PROB_TryStudentTInvTail = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' CAUCHY CLOSED FORM
'------------------------------------------------------------------------------
    'Use the central tangent form when it is well conditioned
        If DegreesFreedom = 1# Then
            If Tail > 0.25 Then
                Result = Tan(PROB_PI * (0.5 - Tail))

    'Use the reciprocal tangent form in the far tail
            Else
                TanValue = Tan(PROB_PI * Tail)

                If Not PROB_TryDivide(1#, TanValue, Result) Then
                    FailMsg = _
                        "Student t quantile overflowed a Double for " & _
                        "DegreesFreedom = 1"
                    Exit Function
                End If
            End If

            PROB_TryStudentTInvTail = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' TWO-DEGREE CLOSED FORM
'------------------------------------------------------------------------------
    'Evaluate the exact two-degree inverse in the logarithmic domain
        If DegreesFreedom = 2# Then
            Numerator = 1# - 2# * Tail

            If Numerator <= 0# Then
                Result = 0#
                PROB_TryStudentTInvTail = True
                Exit Function
            End If

            LogQuantile = _
                Log(Numerator) - _
                0.5 * ( _
                    Log(2#) + _
                    Log(Tail) + _
                    PROB_Log1p(-Tail))

            If Not PROB_TryExp(LogQuantile, Result) Then
                FailMsg = _
                    "Student t quantile overflowed a Double for " & _
                    "DegreesFreedom = 2"
                Exit Function
            End If

            PROB_TryStudentTInvTail = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' SMALL-DEGREE BETA-INVERSE BRANCH
'------------------------------------------------------------------------------
    'Avoid singular Cornish-Fisher powers when DegreesFreedom is below one half
        If DegreesFreedom < 0.5 Then
            If Not PROB_TF_TryStudentTInvTailSmallDF( _
                Tail, DegreesFreedom, Result, FailMsg) Then
                Exit Function
            End If

            PROB_TryStudentTInvTail = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' CORNISH-FISHER SEED
'------------------------------------------------------------------------------
    'Map the right-tail probability into a positive normal quantile
        Z = -PROB_NormalInvCDFRaw(Tail)
        Z2 = Z * Z

    'Build the third-order Cornish-Fisher approximation
        X = _
            Z + _
            (Z2 * Z + Z) / (4# * DegreesFreedom) + _
            ( _
                5# * Z2 * Z2 * Z + _
                16# * Z2 * Z + _
                3# * Z _
            ) / (96# * DegreesFreedom * DegreesFreedom) + _
            ( _
                3# * Z2 * Z2 * Z2 * Z + _
                19# * Z2 * Z2 * Z + _
                17# * Z2 * Z - _
                15# * Z _
            ) / ( _
                384# * _
                DegreesFreedom * _
                DegreesFreedom * _
                DegreesFreedom)

    'Use a safe positive fallback if the approximation is unusable
        If X <= 0# Or Not PROB_IsFinite(X) Then X = 1#

'------------------------------------------------------------------------------
' INITIALIZE BRACKET
'------------------------------------------------------------------------------
    'Start with the support lower bound and no known upper bracket
        Low = 0#
        High = 0#
        HasHigh = False
        Converged = False

'------------------------------------------------------------------------------
' SAFEGUARDED NEWTON ITERATION
'------------------------------------------------------------------------------
        For IterIdx = 1 To PROB_T_INV_MAX_ITER
            'Evaluate the tail at the current iterate
                If Not PROB_TryStudentTTail( _
                    X, DegreesFreedom, TailAtX, FailMsg) Then
                    Exit Function
                End If

            'Form the tail residual
                Residual = TailAtX - Tail

            'Update the monotone bracket
                If Residual > 0# Then
                    If X > Low Then Low = X
                Else
                    If (Not HasHigh) Or X < High Then High = X
                    HasHigh = True
                End If

            'Evaluate the analytic derivative magnitude
                If Not PROB_TryStudentTPDF( _
                    X, DegreesFreedom, Density, FailMsg) Then
                    Exit Function
                End If

            'Use bisection or bracket expansion when the density is unavailable
                If Density <= 0# Then
                    If HasHigh Then
                        XNew = Low + 0.5 * (High - Low)
                    ElseIf Not PROB_TryMultiply(2#, X, XNew) Then
                        FailMsg = _
                            "Student t inverse bracket expansion " & _
                            "overflowed a Double"
                        Exit Function
                    End If

            'Use bisection or expansion when the Newton division overflows
                ElseIf Not PROB_TryDivide( _
                    Residual, Density, NewtonStep) Then

                    If HasHigh Then
                        XNew = Low + 0.5 * (High - Low)
                    ElseIf Not PROB_TryMultiply(2#, X, XNew) Then
                        FailMsg = _
                            "Student t inverse Newton step overflowed a Double"
                        Exit Function
                    End If

            'Use bisection or expansion when the Newton addition overflows
                ElseIf Not PROB_TryAdd(X, NewtonStep, XNew) Then
                    If HasHigh Then
                        XNew = Low + 0.5 * (High - Low)
                    ElseIf Not PROB_TryMultiply(2#, X, XNew) Then
                        FailMsg = _
                            "Student t inverse iterate overflowed a Double"
                        Exit Function
                    End If

            'Safeguard a valid Newton candidate against the current bracket
                Else
                    If HasHigh Then
                        If XNew <= Low Or XNew >= High Then
                            XNew = Low + 0.5 * (High - Low)
                        End If
                    ElseIf XNew <= Low Then
                        If Not PROB_TryMultiply(2#, X, XNew) Then
                            FailMsg = _
                                "Student t inverse bracket expansion " & _
                                "overflowed a Double"
                            Exit Function
                        End If
                    End If
                End If

            'Accept a step that cannot move at the current Double resolution
                If Abs(XNew - X) <= PROB_EPS * Abs(XNew) Or XNew = X Then
                    X = XNew
                    Converged = True
                    Exit For
                End If

            'Advance to the next iterate
                X = XNew
        Next IterIdx

'------------------------------------------------------------------------------
' CHECK CONVERGENCE
'------------------------------------------------------------------------------
    'Reject a solver that exhausted the iteration budget
        If Not Converged Then
            FailMsg = _
                "Student t inverse failed to converge in " & _
                PROB_T_INV_MAX_ITER & _
                " iterations for DegreesFreedom = " & _
                DegreesFreedom
            Exit Function
        End If

'------------------------------------------------------------------------------
' POLISH ON THE LARGE-DF ROUTE
'------------------------------------------------------------------------------
    'Remove the Doubles the loop's 1E-15 stopping step can leave, with plain
    'Newton steps on the accurate large-df tail (#34)
        If DegreesFreedom >= PROB_T_LDF_MIN_DF And Tail <= PROB_T_LDF_POLISH_MAX_TAIL Then
            For PolishIdx = 1 To PROB_T_LDF_POLISH_STEPS
                If X > PROB_T_LDF_MAX_ABS_T Then Exit For
                If Not PROB_TryStudentTTail(X, DegreesFreedom, TailAtX, FailMsg) Then Exit Function
                If Not PROB_TryStudentTPDF(X, DegreesFreedom, Density, FailMsg) Then Exit Function
                If Density <= 0# Then Exit For
                XNew = X + (TailAtX - Tail) / Density
                If XNew = X Then Exit For
                X = XNew
            Next PolishIdx
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Return the converged non-negative quantile
        Result = X
        PROB_TryStudentTInvTail = True
End Function

'==============================================================================
' PRIVATE LOGARITHMIC AND RATIO HELPERS
'==============================================================================

Private Function PROB_TF_LogOnePlusExp( _
    ByVal LogRatio As Double) _
    As Double
'
'==============================================================================
' PROB_TF_LogOnePlusExp
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(1 + Exp(LogRatio)) without overflow or cancellation.
'
' INPUTS
'   LogRatio  Finite logarithmic ratio.
'
' RETURNS
'   Double
'     Stable softplus value.
'
' NUMERICAL METHOD
'   - Positive LogRatio:
'       LogRatio + Log1p(Exp(-LogRatio)).
'   - Non-positive LogRatio:
'       Log1p(Exp(LogRatio)).
'
' DEPENDENCIES
'   - PROB_TryExp
'   - PROB_Log1p
'
' CALLED FROM
'   - K_STATS_F_Density
'   - PROB_TF_TryLogOnePlusSquareRatio
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SmallTerm           As Double          'Exponentiated small-side term

'------------------------------------------------------------------------------
' COMPUTE SOFTPLUS
'------------------------------------------------------------------------------
    'Use the complemented form for a positive logarithmic ratio
        If LogRatio > 0# Then
            If Not PROB_TryExp(-LogRatio, SmallTerm) Then
                SmallTerm = 0#
            End If

            PROB_TF_LogOnePlusExp = _
                LogRatio + PROB_Log1p(SmallTerm)

    'Use the direct form for a non-positive logarithmic ratio
        Else
            If Not PROB_TryExp(LogRatio, SmallTerm) Then
                SmallTerm = 0#
            End If

            PROB_TF_LogOnePlusExp = PROB_Log1p(SmallTerm)
        End If
End Function

Private Sub PROB_TF_LogisticPair( _
    ByVal LogRatio As Double, _
    ByRef LeftValue As Double, _
    ByRef RightValue As Double)
'
'==============================================================================
' PROB_TF_LogisticPair
'------------------------------------------------------------------------------
' PURPOSE
'   Forms r / (1 + r) and 1 / (1 + r) directly from Log(r).
'
' INPUTS
'   LogRatio  Finite logarithm of a positive ratio r.
'
' OUTPUTS
'   LeftValue   r / (1 + r).
'   RightValue  1 / (1 + r).
'
' NUMERICAL METHOD
'   Exponentiates only the non-positive side of the ratio. The routine therefore
'   never forms r when r lies outside the representable Double range.
'
' DEPENDENCIES
'   - PROB_TryExp
'
' CALLED FROM
'   - K_STATS_F_Cumulative
'   - K_STATS_F_Survival
'   - PROB_TF_TrySquareRatioPair
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SmallTerm           As Double          'Exp of the non-positive log-ratio
    Dim Denominator         As Double          'One plus SmallTerm

'------------------------------------------------------------------------------
' COMPUTE COMPLEMENTARY PAIR
'------------------------------------------------------------------------------
    'Use Exp(-LogRatio) when the original ratio is at least one
        If LogRatio >= 0# Then
            If Not PROB_TryExp(-LogRatio, SmallTerm) Then
                SmallTerm = 0#
            End If

            Denominator = 1# + SmallTerm
            LeftValue = 1# / Denominator
            RightValue = SmallTerm / Denominator

    'Use Exp(LogRatio) when the original ratio is below one
        Else
            If Not PROB_TryExp(LogRatio, SmallTerm) Then
                SmallTerm = 0#
            End If

            Denominator = 1# + SmallTerm
            LeftValue = SmallTerm / Denominator
            RightValue = 1# / Denominator
        End If
End Sub

Private Function PROB_TF_TryLogOnePlusSquareRatio( _
    ByVal AbsX As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Result As Double) _
    As Boolean
'
'==============================================================================
' PROB_TF_TryLogOnePlusSquareRatio
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Log(1 + AbsX ^ 2 / DegreesFreedom) without squaring AbsX.
'
' INPUTS
'   AbsX              Non-negative absolute evaluation point.
'   DegreesFreedom    Supported positive degrees of freedom.
'
' OUTPUTS
'   Result  Stable logarithmic ratio term.
'
' RETURNS
'   Boolean
'     True when Result is finite; otherwise False.
'
' NUMERICAL METHOD
'   Forms LogRatio = 2 Log(AbsX) - Log(DegreesFreedom), then evaluates the
'   softplus through PROB_TF_LogOnePlusExp.
'
' DEPENDENCIES
'   - PROB_TF_LogOnePlusExp
'   - PROB_IsFinite
'
' CALLED FROM
'   - PROB_TryStudentTPDF
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogRatio            As Double          'Log(AbsX squared / DF)

'------------------------------------------------------------------------------
' HANDLE ZERO
'------------------------------------------------------------------------------
    'Return Log(1) exactly at the center
        If AbsX = 0# Then
            Result = 0#
            PROB_TF_TryLogOnePlusSquareRatio = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' COMPUTE LOGARITHMIC RATIO
'------------------------------------------------------------------------------
    'Form the logarithmic square ratio without squaring AbsX
        LogRatio = 2# * Log(AbsX) - Log(DegreesFreedom)

    'Evaluate the stable softplus
        Result = PROB_TF_LogOnePlusExp(LogRatio)

'------------------------------------------------------------------------------
' RETURN STATUS
'------------------------------------------------------------------------------
    'Report whether the result is finite
        PROB_TF_TryLogOnePlusSquareRatio = PROB_IsFinite(Result)
End Function

Private Function PROB_TF_TrySquareRatioPair( _
    ByVal AbsX As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef BetaX As Double, _
    ByRef BetaY As Double) _
    As Boolean
'
'==============================================================================
' PROB_TF_TrySquareRatioPair
'------------------------------------------------------------------------------
' PURPOSE
'   Forms DF / (DF + AbsX ^ 2) and AbsX ^ 2 / (DF + AbsX ^ 2) without
'   squaring AbsX.
'
' INPUTS
'   AbsX              Non-negative absolute evaluation point.
'   DegreesFreedom    Supported positive degrees of freedom.
'
' OUTPUTS
'   BetaX  DF / (DF + AbsX ^ 2).
'   BetaY  AbsX ^ 2 / (DF + AbsX ^ 2).
'
' RETURNS
'   Boolean
'     True after the complementary pair has been formed.
'
' DEPENDENCIES
'   - PROB_TF_LogisticPair
'
' CALLED FROM
'   - PROB_TryStudentTTail
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogRatio            As Double          'Log(AbsX squared / DF)

'------------------------------------------------------------------------------
' HANDLE ZERO
'------------------------------------------------------------------------------
    'Return the exact complementary pair at the center
        If AbsX = 0# Then
            BetaX = 1#
            BetaY = 0#
            PROB_TF_TrySquareRatioPair = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' COMPUTE COMPLEMENTARY PAIR
'------------------------------------------------------------------------------
    'Form the logarithmic square ratio without squaring AbsX
        LogRatio = 2# * Log(AbsX) - Log(DegreesFreedom)

    'Map the square ratio into the complementary beta arguments
        PROB_TF_LogisticPair LogRatio, BetaY, BetaX

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report a valid complementary pair
        PROB_TF_TrySquareRatioPair = True
End Function

Private Function PROB_TF_TryStudentTCentralMass( _
    ByVal AbsX As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TF_TryStudentTCentralMass
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates the Student t probability mass from zero to AbsX when a local
'   odd-power expansion is appropriate.
'
' INPUTS
'   AbsX              Strictly positive absolute evaluation point.
'   DegreesFreedom    Supported positive degrees of freedom.
'
' OUTPUTS
'   Result
'     Non-negative central mass when the local expansion is used.
'     Negative sentinel when the caller should use the general beta path.
'
'   FailMsg
'     Detailed numerical failure message on failure.
'
' RETURNS
'   Boolean
'     True  => Result contains either the central mass or the negative sentinel.
'     False => The density or final product could not be resolved.
'
' NUMERICAL METHOD
'   Uses Density(0) * AbsX multiplied by the first correction terms of the local
'   odd-power integral. The expansion is selected only when its curvature proxy
'   is no greater than 1E-8.
'
' DEPENDENCIES
'   - PROB_TryStudentTPDF
'   - PROB_TryMultiply
'   - PROB_TryExp
'   - PROB_Log1p
'
' CALLED FROM
'   - PROB_TryStudentTTail
'
' NOTES
'   A negative Result is a private control sentinel, not a probability and not a
'   public error result.
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogCurvature        As Double          'Logarithm of the curvature proxy
    Dim Curvature           As Double          'Curvature proxy
    Dim DensityZero         As Double          'Student t density at zero
    Dim Correction          As Double          'Local integral correction factor

'------------------------------------------------------------------------------
' INITIALIZE OUTPUTS
'------------------------------------------------------------------------------
    'Use a negative sentinel until the local expansion is selected
        Result = -1#
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' SELECT LOCAL EXPANSION
'------------------------------------------------------------------------------
    'Form the logarithm of X squared times (DF + 1) / DF
        LogCurvature = _
            2# * Log(AbsX) + _
            PROB_Log1p(DegreesFreedom) - _
            Log(DegreesFreedom)

    'Return the sentinel when the local expansion would not be accurate enough
        If LogCurvature > Log(0.00000001) Then
            PROB_TF_TryStudentTCentralMass = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' COMPUTE CENTRAL MASS
'------------------------------------------------------------------------------
    'Recover the small curvature proxy
        If Not PROB_TryExp(LogCurvature, Curvature) Then
            Curvature = 0#
        End If

    'Evaluate the density at the center
        If Not PROB_TryStudentTPDF( _
            0#, DegreesFreedom, DensityZero, FailMsg) Then
            Exit Function
        End If

    'Build the local integral correction
        Correction = _
            1# - _
            Curvature / 6# + _
            Curvature * Curvature * _
                (DegreesFreedom + 3#) / _
                (40# * (DegreesFreedom + 1#))

    'Form the leading density-times-width term under the arithmetic contract
        If Not PROB_TryMultiply(DensityZero, AbsX, Result) Then
            FailMsg = "Student t central probability overflowed"
            Exit Function
        End If

    'Apply the bounded correction factor
        Result = Result * Correction

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report either the local result or the negative sentinel
        PROB_TF_TryStudentTCentralMass = True
End Function

Private Function PROB_TF_TryStudentTInvTailSmallDF( _
    ByVal Tail As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef Result As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TF_TryStudentTInvTailSmallDF
'------------------------------------------------------------------------------
' PURPOSE
'   Inverts the Student t right tail for very small degrees of freedom through
'   the incomplete-beta transformation.
'
' INPUTS
'   Tail              Right-tail probability in (0, 0.5).
'   DegreesFreedom    Positive degrees of freedom below 0.5.
'
' OUTPUTS
'   Result    Non-negative Student t quantile.
'   FailMsg   Detailed numerical failure message on failure.
'
' RETURNS
'   Boolean
'     True  => Result contains a valid quantile.
'     False => Beta inversion or final exponentiation failed.
'
' WHY THIS EXISTS
'   The general Cornish-Fisher seed contains powers of 1 / DegreesFreedom and is
'   unsuitable for very small degrees of freedom. Direct beta inversion avoids
'   those singular intermediate expressions.
'
' DEPENDENCIES
'   - PROB_TryBetaInvRegularized
'   - PROB_TryExp
'
' CALLED FROM
'   - PROB_TryStudentTInvTail
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BetaProbability     As Double          'Incomplete-beta target
    Dim BetaComplement      As Double          'Complementary beta target
    Dim BetaX               As Double          'Incomplete-beta root
    Dim BetaY               As Double          'Complementary root
    Dim LogQuantile         As Double          'Logarithm of the Student t quantile

'------------------------------------------------------------------------------
' INITIALIZE OUTPUTS
'------------------------------------------------------------------------------
    'Clear outputs before attempting the calculation
        Result = 0#
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' INVERT BETA TRANSFORMATION
'------------------------------------------------------------------------------
    'Map the one-sided t tail into the regularized-beta target pair
        BetaProbability = 2# * Tail
        BetaComplement = 2# * (0.5 - Tail)

    'Invert the regularized incomplete beta function
        If Not PROB_TryBetaInvRegularized( _
            BetaProbability, _
            BetaComplement, _
            0.5 * DegreesFreedom, _
            0.5, _
            BetaX, _
            BetaY, _
            FailMsg) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' MAP ROOT BACK TO STUDENT T
'------------------------------------------------------------------------------
    'A zero beta root implies a quantile beyond the Double range
        If BetaX <= 0# Then
            FailMsg = _
                "Student t quantile overflowed for very small " & _
                "DegreesFreedom"
            Exit Function
        End If

    'A zero complement corresponds to the center
        If BetaY <= 0# Then
            Result = 0#
            PROB_TF_TryStudentTInvTailSmallDF = True
            Exit Function
        End If

    'Assemble the Student t quantile in the logarithmic domain
        LogQuantile = _
            0.5 * ( _
                Log(DegreesFreedom) + _
                Log(BetaY) - _
                Log(BetaX))

    'Exponentiate under the shared numerical contract
        If Not PROB_TryExp(LogQuantile, Result) Then
            FailMsg = _
                "Student t quantile overflowed for very small " & _
                "DegreesFreedom"
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report a valid quantile
        PROB_TF_TryStudentTInvTailSmallDF = True
End Function

'==============================================================================
' PRIVATE VALIDATION HELPERS
'==============================================================================

Private Function PROB_TF_ValidateDF( _
    ByVal DegreesFreedom As Double, _
    ByVal DFName As String, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TF_ValidateDF
'------------------------------------------------------------------------------
' PURPOSE
'   Validates one degree-of-freedom parameter and its half-degree argument.
'
' INPUTS
'   DegreesFreedom  Degree parameter to validate.
'   DFName          Parameter name used in diagnostics.
'
' OUTPUTS
'   FailMsg  Detailed validation failure message.
'
' RETURNS
'   Boolean
'     True when DegreesFreedom is positive, finite, within the supported
'     special-function magnitude and large enough that DegreesFreedom / 2 does
'     not underflow to zero.
'
' DEPENDENCIES
'   - PROB_IsPositiveWithinSupportedMagnitude
'
' CALLED FROM
'   - Public Student t, chi-square and F wrappers
'   - PROB_TF_ValidateTwoDF
'   - PROB_TF_ValidateXAndDF
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' INITIALIZE OUTPUT
'------------------------------------------------------------------------------
    'Clear the failure message before validation
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE DEGREE PARAMETER
'------------------------------------------------------------------------------
    'Require a supported positive finite value
        If Not PROB_IsPositiveWithinSupportedMagnitude(DegreesFreedom) Then
            FailMsg = _
                DFName & _
                " must be a finite strictly positive number within the parameter-magnitude guard (< 1E100)"
            Exit Function
        End If

    'Require a positive representable half-degree kernel parameter
        If 0.5 * DegreesFreedom <= 0# Then
            FailMsg = _
                DFName & _
                " is too small for the half-degree special-function parameter"
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report a valid degree parameter
        PROB_TF_ValidateDF = True
End Function

Private Function PROB_F_ValidateEnvelope( _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    ByVal MaxDf As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_F_ValidateEnvelope
'------------------------------------------------------------------------------
' PURPOSE
'   Enforces the measured F envelope PROB_F_MAX_DF (currently 1E10) on the
'   incomplete-beta path behind F_Cumulative, F_Survival and
'   F_InverseCumulative; BOTH degrees of freedom must stay within it. The cap
'   was raised from 1E5 once CR-P1-02 removed the prefactor cancellation the
'   original bound had been measuring (benchmark/envelope_probe;
'   benchmark/f_envelope records the superseded boundary). The measured status
'   inside the cap is in benchmark/accuracy_contracts.csv (F_* rows); the
'   inverse lost relative accuracy on unbalanced and large-df rows inside the
'   cap until #35. Beyond the cap the kernel is not validated
'   (benchmark/numerical_limitations.csv, IncompleteBeta.ExtremeShape). This
'   restricts the public F surface to its validated domain and returns a clean
'   CVErr rather than a silent inaccurate result. F_Density is not governed by
'   this cap; it has its own PROB_DENSITY_SHAPE_MAX envelope.
'
' RETURNS
'   Boolean
'     True when both degrees of freedom are within PROB_F_MAX_DF.
'==============================================================================
'
    FailMsg = vbNullString

    If DegreesFreedom1 > MaxDf Or DegreesFreedom2 > MaxDf Then
        FailMsg = _
            "F degrees of freedom exceed the validated accuracy envelope " & _
            "(both must be <= " & MaxDf & "); the incomplete-beta kernel is " & _
            "not accuracy-validated beyond this range"
        Exit Function
    End If

    PROB_F_ValidateEnvelope = True
End Function

Private Function PROB_T_ValidateEnvelope( _
    ByVal DegreesFreedom As Double, _
    ByVal MaxDf As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_T_ValidateEnvelope
'------------------------------------------------------------------------------
' PURPOSE
'   Enforces the measured Student t envelope PROB_T_MAX_DF (currently 1E8) on
'   the incomplete-beta tail behind StudentT_Cumulative, StudentT_Survival and
'   StudentT_InverseCumulative. The cap was raised from 1E6 once CR-P1-02
'   removed the prefactor cancellation that the original boundary had actually
'   been measuring (benchmark/envelope_probe). Inside the cap the general
'   incomplete-beta tail degrades from about df 1E5; there the upper tail
'   comes from the order-5 expansion up to Abs(t) = 8 (#34,
'   benchmark/student_t_large_df_study) and from the near-one route above it
'   (#213). The measured
'   status is in benchmark/accuracy_contracts.csv and
'   benchmark/numerical_limitations.csv (IncompleteBeta.StudentTLargeDF).
'   Beyond the cap this returns a clean CVErr rather than a silent inaccurate
'   result. StudentT_Density is not restricted.
'
' RETURNS
'   Boolean
'     True when df is within PROB_T_MAX_DF.
'
' UPDATED
'   2026-07-25 - Strict validated-domain policy for the incomplete-beta t path.
'   2026-07-29 - Cap raised from 1E6 to 1E8 after CR-P1-02
'                (benchmark/envelope_probe).
'==============================================================================
'
    FailMsg = vbNullString

    If DegreesFreedom > MaxDf Then
        FailMsg = _
            "Student t degrees of freedom exceed the validated accuracy " & _
            "envelope (df must be <= " & MaxDf & "); the incomplete-beta tail " & _
            "is not accuracy-validated beyond this range"
        Exit Function
    End If

    PROB_T_ValidateEnvelope = True
End Function

Private Function PROB_CHI_ValidateEnvelope( _
    ByVal DegreesFreedom As Double, _
    ByVal MaxDf As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_CHI_ValidateEnvelope
'------------------------------------------------------------------------------
' PURPOSE
'   Enforces the chi-square cap PROB_CHI_MAX_DF (currently 1E8) on the
'   incomplete-gamma path behind ChiSquare_Cumulative, ChiSquare_Survival and
'   ChiSquare_InverseCumulative. The cap is the end of the measured range, not
'   a measured accuracy limit. benchmark/envelope_probe (2026-07) found the
'   lower-tail series reaching PROB_GAMMA_MAX_ITER above it; since the routed
'   P and Q of #314 answer first, how far the path reaches is not measured.
'   The earlier divergence at df 1E16
'   (benchmark/tchi_large_df) was the CR-P1-02 prefactor cancellation, not an
'   intrinsic limit. The measured status is in benchmark/accuracy_contracts.csv
'   and benchmark/numerical_limitations.csv (IncompleteGamma.ChiSquareLargeDF).
'   This returns a clean CVErr rather than an unvalidated result.
'   ChiSquare_Density is not governed by this cap; it has its own
'   PROB_DENSITY_SHAPE_MAX envelope.
'
' RETURNS
'   Boolean
'     True when df is within PROB_CHI_MAX_DF.
'
' UPDATED
'   2026-07-25 - Strict validated-domain policy for the incomplete-gamma path.
'   2026-07-29 - Cap raised from 1E6 to 1E8 after CR-P1-02
'                (benchmark/envelope_probe).
'==============================================================================
'
    FailMsg = vbNullString

    If DegreesFreedom > MaxDf Then
        FailMsg = _
            "Chi-square degrees of freedom exceed the validated accuracy " & _
            "envelope (df must be <= " & MaxDf & "); the incomplete-gamma path " & _
            "is not accuracy-validated beyond this range"
        Exit Function
    End If

    PROB_CHI_ValidateEnvelope = True
End Function

Private Function PROB_TF_ValidateTwoDF( _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TF_ValidateTwoDF
'------------------------------------------------------------------------------
' PURPOSE
'   Validates the numerator and denominator degree parameters of the F family.
'
' INPUTS
'   DegreesFreedom1  Numerator degrees of freedom.
'   DegreesFreedom2  Denominator degrees of freedom.
'
' OUTPUTS
'   FailMsg  Detailed validation failure message.
'
' RETURNS
'   Boolean
'     True when both degree parameters pass PROB_TF_ValidateDF.
'
' DEPENDENCIES
'   - PROB_TF_ValidateDF
'
' CALLED FROM
'   - K_STATS_F_InverseCumulative
'   - PROB_TF_ValidateXAndTwoDF
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' VALIDATE DEGREE PARAMETERS
'------------------------------------------------------------------------------
    'Validate numerator degrees of freedom
        If Not PROB_TF_ValidateDF( _
            DegreesFreedom1, "DegreesFreedom1", FailMsg) Then
            Exit Function
        End If

    'Validate denominator degrees of freedom
        If Not PROB_TF_ValidateDF( _
            DegreesFreedom2, "DegreesFreedom2", FailMsg) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report two valid degree parameters
        PROB_TF_ValidateTwoDF = True
End Function

Private Function PROB_TF_ValidateXAndDF( _
    ByVal X As Double, _
    ByVal DegreesFreedom As Double, _
    ByRef FailMsg As String, _
    ByVal DFName As String) _
    As Boolean
'
'==============================================================================
' PROB_TF_ValidateXAndDF
'------------------------------------------------------------------------------
' PURPOSE
'   Validates a finite evaluation point and one degree parameter.
'
' INPUTS
'   X                 Evaluation point.
'   DegreesFreedom    Degree parameter.
'   DFName            Parameter name used in diagnostics.
'
' OUTPUTS
'   FailMsg  Detailed validation failure message.
'
' RETURNS
'   Boolean
'     True when X is finite and DegreesFreedom passes PROB_TF_ValidateDF.
'
' DEPENDENCIES
'   - PROB_IsFinite
'   - PROB_TF_ValidateDF
'
' CALLED FROM
'   - Student t density, cumulative and survival wrappers
'   - Chi-square density, cumulative and survival wrappers
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' INITIALIZE OUTPUT
'------------------------------------------------------------------------------
    'Clear the failure message before validation
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Require a finite evaluation point
        If Not PROB_IsFinite(X) Then
            FailMsg = "X must be a finite number"
            Exit Function
        End If

    'Validate the degree parameter
        If Not PROB_TF_ValidateDF( _
            DegreesFreedom, DFName, FailMsg) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report valid inputs
        PROB_TF_ValidateXAndDF = True
End Function

Private Function PROB_TF_ValidateXAndTwoDF( _
    ByVal X As Double, _
    ByVal DegreesFreedom1 As Double, _
    ByVal DegreesFreedom2 As Double, _
    ByRef FailMsg As String) _
    As Boolean
'
'==============================================================================
' PROB_TF_ValidateXAndTwoDF
'------------------------------------------------------------------------------
' PURPOSE
'   Validates a finite F evaluation point and two degree parameters.
'
' INPUTS
'   X                 Evaluation point.
'   DegreesFreedom1   Numerator degrees of freedom.
'   DegreesFreedom2   Denominator degrees of freedom.
'
' OUTPUTS
'   FailMsg  Detailed validation failure message.
'
' RETURNS
'   Boolean
'     True when X is finite and both degree parameters pass validation.
'
' DEPENDENCIES
'   - PROB_IsFinite
'   - PROB_TF_ValidateTwoDF
'
' CALLED FROM
'   - K_STATS_F_Density
'   - K_STATS_F_Cumulative
'   - K_STATS_F_Survival
'
' UPDATED
'   2026-07-21
'==============================================================================
'
'------------------------------------------------------------------------------
' INITIALIZE OUTPUT
'------------------------------------------------------------------------------
    'Clear the failure message before validation
        FailMsg = vbNullString

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Require a finite evaluation point
        If Not PROB_IsFinite(X) Then
            FailMsg = "X must be a finite number"
            Exit Function
        End If

    'Validate both degree parameters
        If Not PROB_TF_ValidateTwoDF( _
            DegreesFreedom1, DegreesFreedom2, FailMsg) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    'Report valid inputs
        PROB_TF_ValidateXAndTwoDF = True
End Function
