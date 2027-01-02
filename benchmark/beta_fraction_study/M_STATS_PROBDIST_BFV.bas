Attribute VB_Name = "M_STATS_PROBDIST_BFV"
Option Explicit

'
'------------------------------------------------------------------------------
'                         MODULE: M_STATS_PROBDIST_BFV
'------------------------------------------------------------------------------
' PURPOSE
'   Measures, in Excel, the candidates for the incomplete beta below
'   A + B = 1E5 (#626): the value and the time per call of each. Times also
'   the factor of before and after #175 beside the library (#603)
'
' WHY THIS EXISTS
'   The continued fraction and the common factor lose digits separately.
'   Each is corrected here alone and together with the other, outside the
'   library, so the choice and its thresholds rest on measured figures and no
'   production code changes before they are known
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Export_BetaFractionVariants fills the value of each candidate
'   - Export_BetaFractionKernelCost fills the time per call of each candidate
'   - Export_BetaPrefactorCost fills the time per call and the value of the
'     literal factor, the Loader factor and the library (#603)
'
' ERROR POLICY
'   The exports report a failure in a message and leave the grid as found
'
' DEPENDENCIES
'   The public kernels PROB_TryBetaRegularized, PROB_TryBetaLogPdf,
'   PROB_TryBetaContinuedFraction, PROB_TryBetaDensityPair,
'   PROB_StirlingError, PROB_LogBeta, PROB_TryExp, the constants PROB_MACH_EPS
'   and PROB_HALF_LOG_TWO_PI; K_STATS_Beta_Cumulative and
'   K_STATS_Beta_Survival; kernel32 for the clock
'
' NOTES
'   benchmark/beta_fraction_study holds the model of these candidates, the
'   grids, the registration and the measurements. The fraction is written
'   from the coefficients published by DiDonato and Morris, ACM Transactions
'   on Mathematical Software 18 (1992) 360-373
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE TYPES
'------------------------------------------------------------------------------
    'One Double and its two 32-bit words, for exact transport through text
    Private Type BFV_Words
        Low                     As Long
        High                    As Long
    End Type

    Private Type BFV_Number
        Value                   As Double
    End Type

'------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'------------------------------------------------------------------------------
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" ( _
        ByRef Value As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" ( _
        ByRef Value As Currency) As Long

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const BFV_MIN_SECONDS     As Double  = 0.05                  'Shortest round that is kept
    Private Const BFV_ROUNDS          As Long    = 5                     'Rounds timed; the fastest is kept
    Private Const BFV_MAX_CALLS       As Long    = 67108864              'Largest repetition count of a round
    Private Const BFV_SERIES_LIMIT    As Double  = 0.5                   'Scaled difference below which the deviance is its series
    Private Const BFV_SERIES_TERMS    As Long    = 1000                  'Terms of the deviance series
    Private Const BFV_STOP            As Double  = 0.000000000000001     'Relative change at which the new fraction stops
    Private Const BFV_MAX_STEPS       As Long    = 100000                'Steps of the new fraction
    Private Const BFV_TINY_PRODUCT    As Double  = 1E-290                'Mean below which the careful factor declines

    'The candidates
    Private Const BFV_EMPTY           As Long    = 1                     'The cost of the timing loop alone
    Private Const BFV_OLD             As Long    = 2                     'PROB_TryBetaRegularized, the route of today
    Private Const BFV_FRACTION        As Long    = 3                     'The factor of today and the new fraction
    Private Const BFV_FACTOR          As Long    = 4                     'The careful factor and the fraction of today
    Private Const BFV_BOTH            As Long    = 5                     'The careful factor and the new fraction
    Private Const BFV_LENTZ           As Long    = 6                     'As BFV_BOTH, the fraction in Lentz's form
    Private Const BFV_PAIR            As Long    = 7                     'The factor as a pair of Doubles and the new fraction
    Private Const BFV_LITERAL         As Long    = 8                     'The route of before #175: literal factor, fraction of before
    Private Const BFV_LOADER          As Long    = 9                     'The route of #175: Loader factor, fraction of before


Public Sub Export_BetaFractionVariants()

'
'------------------------------------------------------------------------------
'                     EXPORT THE VALUES OF THE CANDIDATES
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the measurement columns of
'   beta_fraction_variant_grid.csv
'
' WHY THIS EXISTS
'   The accuracy of each candidate is measured at the same points, on the
'   bits of the arguments and of the results
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates the grid beside the workbook, or asks for it
'   - Measures every row through ExportFile
'   - Reports the number of rows written
'
' ERROR POLICY
'   ExportFile reports a failure itself and leaves the grid as found; this
'   macro then stops without a message of its own
'
' DEPENDENCIES
'   ExportFile
'
' NOTES
'   ci/Export-ExcelGrids.ps1 runs it on the runner as the study export
'   bfv_variant
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Measure every row of the grid
        Filled = ExportFile("beta_fraction_variant_grid.csv", _
            "Beta fraction variants", False, Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta fraction variants complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta fraction variants"

End Sub

Public Sub Export_BetaFractionKernelCost()

'
'------------------------------------------------------------------------------
'                      EXPORT THE TIMES OF THE CANDIDATES
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the measurement columns of
'   beta_fraction_kernel_cost_grid.csv
'
' WHY THIS EXISTS
'   The time of each candidate is measured with the same loop on the same
'   host, so the compromise between accuracy and speed is a measured one
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates the grid beside the workbook, or asks for it
'   - Measures every row through ExportFile
'   - Reports the number of rows written
'
' ERROR POLICY
'   ExportFile reports a failure itself and leaves the grid as found; this
'   macro then stops without a message of its own
'
' DEPENDENCIES
'   ExportFile
'
' NOTES
'   ci/Export-ExcelGrids.ps1 runs it on the runner as the study export
'   bfv_cost
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Measure every row of the grid
        Filled = ExportFile("beta_fraction_kernel_cost_grid.csv", _
            "Beta fraction kernel cost", True, Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta fraction kernel cost complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta fraction kernel cost"

End Sub

Public Sub Export_BetaPrefactorCost()

'
'------------------------------------------------------------------------------
'                   EXPORT THE TIMES OF THE COMMON FACTOR
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the measurement columns of
'   beta_prefactor_cost_grid.csv
'
' WHY THIS EXISTS
'   The repair of #175 was accepted on its accuracy alone. The two factors and
'   the library are timed here in one run, so the cost of that repair is
'   measured without the difference between two runs (#603)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates the grid beside the workbook, or asks for it
'   - Measures every row through ExportFile
'   - Reports the number of rows written
'
' ERROR POLICY
'   ExportFile reports a failure itself and leaves the grid as found; this
'   macro then stops without a message of its own
'
' DEPENDENCIES
'   ExportFile
'
' NOTES
'   ci/Export-ExcelGrids.ps1 runs it on the runner as the study export
'   bpc_cost; benchmark/beta_prefactor_study/prefactor_cost.py reads the
'   result
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Measure every row of the grid
        Filled = ExportFile("beta_prefactor_cost_grid.csv", _
            "Beta prefactor cost", True, Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta prefactor cost complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta prefactor cost"

End Sub

Private Function ExportFile( _
    ByVal FileName As String, _
    ByVal Title As String, _
    ByVal Timed As Boolean, _
    ByRef Path As String) _
    As Long
'
'------------------------------------------------------------------------------
'                      MEASURE EVERY ROW OF THE GRID FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the measurement columns of a grid file, row by row
'
' WHY THIS EXISTS
'   The grid is the contract between the generator, the runner and the judge:
'   the keys are written by the generator and only the measurements here
'
' INPUTS
'   FileName
'     Name of the grid file
'
'   Title
'     Title of the messages
'
'   Timed
'     TRUE for the cost grid, FALSE for the value grid
'
'   Path
'     Receives the path of the file written
'
' RETURNS
'   The number of rows written, or -1 when the file was not chosen or the
'   export failed
'
' BEHAVIOR
'   - Reads the whole file, measures every data row, rewrites the file
'   - A row with too few fields is left as it is and not counted
'
' ERROR POLICY
'   A failure is reported in a message and returns -1; the success is
'   reported by the caller
'
' DEPENDENCIES
'   ResolveGridPath, ObserveValues, ObserveTime
'
' NOTES
'   Value grid: point_id, class, tail, a, b, x, reference, then the library
'   and the six candidates. Cost grid: point_id, class, kernel, tail, a, b, x,
'   calls, us_per_call, note; the prefactor cost grid has the value as an
'   eleventh field. Arguments are written as the 16 digits of their bits
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Lines()             As String          'File lines
    Dim Raw                 As String          'File contents
    Dim FileNum             As Integer         'Input file handle
    Dim OutNum              As Integer         'Output file handle
    Dim Cols                As Variant         'Split fields of one row
    Dim LastField           As Long            'Index of the last field of a row
    Dim Filled              As Long            'Rows written
    Dim I                   As Long            'Row index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Route a failure to the handler
        On Error GoTo ErrorHandler
    'Locate the file; stop when the picker was cancelled
        ExportFile = -1
        Path = ResolveGridPath(FileName, Title)
        If Len(Path) = 0 Then Exit Function
    'The cost grid has ten fields and the value grid fourteen
        If Timed Then LastField = 9 Else LastField = 13

'------------------------------------------------------------------------------
' READ THE FILE
'------------------------------------------------------------------------------
    'Read the whole file and split it into lines
        FileNum = FreeFile
        Open Path For Input As #FileNum
        Raw = Input$(LOF(FileNum), FileNum)
        Close #FileNum
        Raw = Replace(Raw, vbCrLf, vbLf)
        Raw = Replace(Raw, vbCr, vbLf)
        Lines = Split(Raw, vbLf)

'------------------------------------------------------------------------------
' MEASURE THE ROWS
'------------------------------------------------------------------------------
    'Row 0 is the header; measure each data row with enough fields
        For I = 1 To UBound(Lines)
            If Len(Trim$(Lines(I))) > 0 Then
                Cols = Split(Lines(I), ",")
                If UBound(Cols) >= LastField Then
                    If Timed Then
                        ObserveTime Cols
                    Else
                        ObserveValues Cols
                    End If
                    Lines(I) = Join(Cols, ",")
                    Filled = Filled + 1
                End If
            End If
        Next I

'------------------------------------------------------------------------------
' WRITE THE FILE
'------------------------------------------------------------------------------
    'Write every line back, without a trailing empty line
        OutNum = FreeFile
        Open Path For Output As #OutNum
        For I = 0 To UBound(Lines)
            If I < UBound(Lines) Or Len(Lines(I)) > 0 Then Print #OutNum, Lines(I)
        Next I
        Close #OutNum

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Return the rows written
        ExportFile = Filled
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the failure before any other call changes Err
        MsgBox Title & " failed: " & Err.Description, vbExclamation, Title
    'Close whatever is open, ignoring a handle that is not
        On Error Resume Next
        Close #FileNum
        Close #OutNum
        On Error GoTo 0
    'Return the failure
        ExportFile = -1

End Function

Private Sub ObserveValues( _
    ByRef Cols As Variant)
'
'------------------------------------------------------------------------------
'                          FILL THE VALUES OF ONE ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the library's value and that of each candidate at one point
'
' WHY THIS EXISTS
'   Every candidate meets the same bits
'
' INPUTS
'   Cols
'     Fields of the row; the last seven are set
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - The library's value comes from the public function of the row's tail
'   - A candidate that declines writes NONE, an error value CVERR
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   RunKernel, FromBits, ToBits, K_STATS_Beta_Cumulative,
'   K_STATS_Beta_Survival
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim A                   As Double          'First shape
    Dim B                   As Double          'Second shape
    Dim X                   As Double          'Argument
    Dim Value               As Double          'Value of a candidate
    Dim Observed            As Variant         'Value of the public function
    Dim Code                As Long            'Candidate

'------------------------------------------------------------------------------
' FILL THE ROW
'------------------------------------------------------------------------------
    'Read the arguments from their bits
        A = FromBits(CStr(Cols(3)))
        B = FromBits(CStr(Cols(4)))
        X = FromBits(CStr(Cols(5)))
    'Write the value of the public function
        If Cols(2) = "S" Then
            Observed = K_STATS_Beta_Survival(X, A, B)
        Else
            Observed = K_STATS_Beta_Cumulative(X, A, B)
        End If
        If IsError(Observed) Then
            Cols(7) = "CVERR"
        Else
            Cols(7) = ToBits(CDbl(Observed))
        End If
    'Write the value of each candidate, in the order of their codes
        For Code = BFV_OLD To BFV_PAIR
            If RunKernel(Code, CStr(Cols(2)) = "S", X, A, B, Value) Then
                Cols(6 + Code) = ToBits(Value)
            Else
                Cols(6 + Code) = "NONE"
            End If
        Next Code

End Sub

Private Sub ObserveTime( _
    ByRef Cols As Variant)
'
'------------------------------------------------------------------------------
'                           FILL THE TIME OF ONE ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the calls timed, the microseconds per call and a note
'
' WHY THIS EXISTS
'   One call is too short to time: the count doubles until a round lasts long
'   enough, and the fastest of several rounds is kept, because what slows a
'   round down is not the candidate
'
' INPUTS
'   Cols
'     Fields of the row; those from calls on are set
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - One call comes first, so a candidate that declines is not repeated
'   - The count doubles until a round takes BFV_MIN_SECONDS or reaches
'     BFV_MAX_CALLS
'   - BFV_ROUNDS rounds in all are timed at the final count
'   - A row with an eleventh field also receives the bits of the value
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   RunKernel, KernelCode, FromBits, ToBits, Micro, QueryPerformanceCounter,
'   QueryPerformanceFrequency
'
' NOTES
'   Every figure includes the cost of RunKernel; the kernel Empty is that cost
'   alone and the judge subtracts it
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Frequency           As Currency        'Ticks of the clock per second
    Dim T0                  As Currency        'Clock at the start of a round
    Dim T1                  As Currency        'Clock at the end of a round
    Dim Elapsed             As Double          'Seconds of a round
    Dim Best                As Double          'Seconds of the fastest round
    Dim Code                As Long            'Candidate
    Dim Upper               As Boolean         'TRUE for the survival function
    Dim A                   As Double          'First shape
    Dim B                   As Double          'Second shape
    Dim X                   As Double          'Argument
    Dim Value               As Double          'Value of the candidate
    Dim OK                  As Boolean         'TRUE when the candidate answered
    Dim N                   As Long            'Repetitions of a round
    Dim K                   As Long            'Repetition index
    Dim Pass                As Long            'Round index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Write a failure first, then read the row
        Cols(7) = "0"
        Cols(8) = "0.000"
        Cols(9) = "ok=0"
        Code = KernelCode(CStr(Cols(2)))
        Upper = (CStr(Cols(3)) = "S")
        If Code > BFV_EMPTY Then
            A = FromBits(CStr(Cols(4)))
            B = FromBits(CStr(Cols(5)))
            X = FromBits(CStr(Cols(6)))
        End If
    'Leave an unknown candidate, or a host without the clock
        If Code = 0 Then Exit Sub
        QueryPerformanceFrequency Frequency
        If Frequency <= 0@ Then Exit Sub

'------------------------------------------------------------------------------
' TIME THE ROUNDS
'------------------------------------------------------------------------------
    'Double the count until a round lasts long enough
        N = 1
        Do
            QueryPerformanceCounter T0
            For K = 1 To N
                OK = RunKernel(Code, Upper, X, A, B, Value)
            Next K
            QueryPerformanceCounter T1
            If Not OK Then Exit Sub
            Elapsed = CDbl(T1 - T0) / CDbl(Frequency)
            If Elapsed >= BFV_MIN_SECONDS Or N >= BFV_MAX_CALLS Then Exit Do
            N = N * 2
        Loop
        Best = Elapsed
    'Keep the fastest round at the final count
        For Pass = 2 To BFV_ROUNDS
            QueryPerformanceCounter T0
            For K = 1 To N
                OK = RunKernel(Code, Upper, X, A, B, Value)
            Next K
            QueryPerformanceCounter T1
            Elapsed = CDbl(T1 - T0) / CDbl(Frequency)
            If Elapsed < Best Then Best = Elapsed
        Next Pass

'------------------------------------------------------------------------------
' FILL THE ROW
'------------------------------------------------------------------------------
    'Write the microseconds per call of the fastest round
        Cols(7) = CStr(N)
        Cols(8) = Micro(Best / N * 1000000#)
        Cols(9) = "ok=1"
    'Write the value where the grid asks for it
        If UBound(Cols) >= 10 Then
            If Code = BFV_EMPTY Then Cols(10) = "NONE" Else Cols(10) = ToBits(Value)
        End If

End Sub

Private Function KernelCode( _
    ByVal KernelName As String) _
    As Long
'
'------------------------------------------------------------------------------
'                             CODE OF A CANDIDATE
'------------------------------------------------------------------------------
' PURPOSE
'   The code of a candidate the cost grid names
'
' WHY THIS EXISTS
'   The name is compared once per row, not once per timed call
'
' INPUTS
'   KernelName
'     Name of the candidate as the grid writes it
'
' RETURNS
'   One of the BFV_ codes, or zero for a name this module does not know
'
' BEHAVIOR
'   Compares the name with each known one, case sensitively
'
' ERROR POLICY
'   Raises nothing
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pick the code of the name
        Select Case KernelName
            Case "empty"
                KernelCode = BFV_EMPTY
            Case "old", "library"
                KernelCode = BFV_OLD
            Case "fraction"
                KernelCode = BFV_FRACTION
            Case "factor"
                KernelCode = BFV_FACTOR
            Case "both"
                KernelCode = BFV_BOTH
            Case "lentz"
                KernelCode = BFV_LENTZ
            Case "pair"
                KernelCode = BFV_PAIR
            Case "literal"
                KernelCode = BFV_LITERAL
            Case "loader"
                KernelCode = BFV_LOADER
        End Select

End Function

Private Function RunKernel( _
    ByVal Code As Long, _
    ByVal Upper As Boolean, _
    ByVal X As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                           CALL ONE CANDIDATE ONCE
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates one tail of the Beta distribution by one candidate
'
' WHY THIS EXISTS
'   The value export and the timing loop need one entry point
'
' INPUTS
'   Code
'     One of the BFV_ codes
'
'   Upper
'     TRUE for the survival function
'
'   X
'     Argument, strictly between zero and one
'
'   A
'     First shape
'
'   B
'     Second shape
'
'   Result
'     Receives the value
'
' RETURNS
'   TRUE when the candidate answered
'
' BEHAVIOR
'   Passes the argument and its complement as the public functions do: the
'   survival function exchanges them and the two shapes
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   TryCandidate, TryPrefactorRoute, PROB_TryBetaRegularized
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FailMsg             As String          'Failure text of the library kernel

'------------------------------------------------------------------------------
' CALL THE CANDIDATE
'------------------------------------------------------------------------------
    'Return at once for the timing loop alone
        If Code = BFV_EMPTY Then
            RunKernel = True
            Exit Function
        End If
    'Call the route of today, or the candidate
        If Code = BFV_OLD Then
            If Upper Then
                RunKernel = PROB_TryBetaRegularized(1# - X, X, B, A, Result, FailMsg)
            Else
                RunKernel = PROB_TryBetaRegularized(X, 1# - X, A, B, Result, FailMsg)
            End If
        ElseIf Code >= BFV_LITERAL Then
            If Upper Then
                RunKernel = TryPrefactorRoute(Code = BFV_LOADER, 1# - X, X, B, A, Result)
            Else
                RunKernel = TryPrefactorRoute(Code = BFV_LOADER, X, 1# - X, A, B, Result)
            End If
        ElseIf Upper Then
            RunKernel = TryCandidate(Code, 1# - X, X, B, A, Result)
        Else
            RunKernel = TryCandidate(Code, X, 1# - X, A, B, Result)
        End If

End Function

Private Function TryPrefactorRoute( _
    ByVal UsesLoader As Boolean, _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                REGULARIZED INCOMPLETE BETA BEFORE OR AFTER #175
'------------------------------------------------------------------------------
' PURPOSE
'   Computes I_X(A, B) as the library did below A + B = 1000 before #175, or
'   as it did from #175 to #626
'
' WHY THIS EXISTS
'   The library no longer takes either route at most shapes, so the time of
'   the two is measured on copies of its own steps (#603)
'
' INPUTS
'   UsesLoader
'     TRUE for the Loader factor of #175, FALSE for the literal factor
'
'   X
'     Argument, strictly between zero and one
'
'   Y
'     Its complement
'
'   A
'     First shape
'
'   B
'     Second shape
'
'   Result
'     Receives the value
'
' RETURNS
'   TRUE with Result set; FALSE where a kernel reports a failure
'
' BEHAVIOR
'   - Forms the logarithm of X^A * Y^B / Beta(A, B) in the chosen form
'   - Takes the fraction of before at X below the mean and at Y elsewhere
'   - Clamps the value to the closed unit interval
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   PROB_TryBetaLogPdf, PROB_LogBeta, PROB_TryExp,
'   PROB_TryBetaContinuedFraction
'
' NOTES
'   The steps are those of PROB_TryBetaRegularized from its common factor on.
'   The four kernels it calls have the same statements as before #175, except
'   that #175 also took one logarithm in the far deviance of
'   PROB_TryBetaLogPdf
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LogBt               As Double          'Log of the common factor
    Dim Bt                  As Double          'Common factor
    Dim CFValue             As Double          'Continued-fraction value
    Dim Value               As Double          'Working result
    Dim FailMsg             As String          'Failure text of a kernel

'------------------------------------------------------------------------------
' HANDLE BOUNDARIES
'------------------------------------------------------------------------------
    'Return boundary values exactly
        If X <= 0# Then
            Result = 0#
            TryPrefactorRoute = True
            Exit Function
        End If
        If Y <= 0# Then
            Result = 1#
            TryPrefactorRoute = True
            Exit Function
        End If

'------------------------------------------------------------------------------
' COMPUTE THE COMMON FACTOR
'------------------------------------------------------------------------------
    'Form the logarithm by the Loader decomposition or literally
        If UsesLoader Then
            If Not PROB_TryBetaLogPdf(X, Y, A, B, Log(X), Log(Y), LogBt, FailMsg) Then
                Exit Function
            End If
            LogBt = LogBt + Log(X) + Log(Y)
        Else
            LogBt = A * Log(X) + B * Log(Y) - PROB_LogBeta(A, B)
        End If
    'Exponentiate
        If Not PROB_TryExp(LogBt, Bt) Then Exit Function

'------------------------------------------------------------------------------
' EVALUATE THE FRACTION
'------------------------------------------------------------------------------
    'Use the direct expansion where it converges, the reflected one elsewhere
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
    'Clamp to the closed unit interval
        If Value < 0# Then Value = 0#
        If Value > 1# Then Value = 1#
    'Return the value and report success
        Result = Value
        TryPrefactorRoute = True

End Function

Private Function TryCandidate( _
    ByVal Code As Long, _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Result As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                  REGULARIZED INCOMPLETE BETA BY A CANDIDATE
'------------------------------------------------------------------------------
' PURPOSE
'   Computes I_X(A, B) with the factor and the fraction a code names
'
' WHY THIS EXISTS
'   The four combinations separate the gain of each correction
'
' INPUTS
'   Code
'     One of the BFV_ codes from BFV_FRACTION
'
'   X
'     Argument
'
'   Y
'     Its complement
'
'   A
'     First shape
'
'   B
'     Second shape
'
'   Result
'     Receives the value
'
' RETURNS
'   TRUE with Result set; FALSE where a part of the candidate declines
'
' BEHAVIOR
'   - Forms the careful factor, which also gives Lambda = A - (A + B) * X
'   - Replaces the factor for BFV_FRACTION and BFV_PAIR
'   - Takes the fraction at X below the mean and at Y elsewhere
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   TryCarefulFactor, TryNewFraction, PROB_TryBetaLogPdf, PROB_TryExp,
'   PROB_TryBetaDensityPair, PROB_TryBetaContinuedFraction
'
' NOTES
'   The times of BFV_FRACTION and BFV_PAIR include the careful factor, which
'   the first needs for Lambda alone: they are upper bounds
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Factor              As Double          'Common factor
    Dim Lambda              As Double          'A - (A + B) * X
    Dim LogValue            As Double          'Logarithm of the factor of today
    Dim Fraction            As Double          'Value of the fraction
    Dim Value               As Double          'Working result
    Dim Direct              As Boolean         'TRUE when the fraction is taken at X
    Dim FailMsg             As String          'Failure text of a library kernel

'------------------------------------------------------------------------------
' FORM THE COMMON FACTOR
'------------------------------------------------------------------------------
    'Form the careful factor and Lambda
        If Not TryCarefulFactor(X, Y, A, B, Factor, Lambda) Then Exit Function
    'Replace the factor by the one of today, or by the pair of Doubles
        If Code = BFV_FRACTION Then
            If Not PROB_TryBetaLogPdf(X, Y, A, B, Log(X), Log(Y), LogValue, FailMsg) Then Exit Function
            If Not PROB_TryExp(LogValue + Log(X) + Log(Y), Factor) Then Exit Function
        ElseIf Code = BFV_PAIR Then
            If X <= Y Then
                If Not PROB_TryBetaDensityPair(X, A, B, Log(X), Log(Y), Factor) Then Exit Function
            Else
                If Not PROB_TryBetaDensityPair(Y, B, A, Log(Y), Log(X), Factor) Then Exit Function
            End If
            Factor = Factor * X * Y
        End If

'------------------------------------------------------------------------------
' TAKE THE FRACTION
'------------------------------------------------------------------------------
    'Take the fraction at X below the mean and at Y elsewhere
        Direct = (X < (A + 1#) / (A + B + 2#))
        If Code = BFV_FACTOR Then
            If Direct Then
                If Not PROB_TryBetaContinuedFraction(A, B, X, Fraction, FailMsg) Then Exit Function
                Value = Factor * Fraction / A
            Else
                If Not PROB_TryBetaContinuedFraction(B, A, Y, Fraction, FailMsg) Then Exit Function
                Value = 1# - Factor * Fraction / B
            End If
        ElseIf Direct Then
            If Not TryNewFraction(A, B, X, Y, Lambda, Code = BFV_LENTZ, Fraction) Then Exit Function
            Value = Factor * Fraction
        Else
            If Not TryNewFraction(B, A, Y, X, -Lambda, Code = BFV_LENTZ, Fraction) Then Exit Function
            Value = 1# - Factor * Fraction
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the value inside the unit interval
        If Value < 0# Then Value = 0#
        If Value > 1# Then Value = 1#
        Result = Value
        TryCandidate = True

End Function

Private Function TryCarefulFactor( _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef Factor As Double, _
    ByRef Lambda As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                COMMON FACTOR WITH ITS ROUNDING ERRORS CARRIED
'------------------------------------------------------------------------------
' PURPOSE
'   Computes X^A * Y^B / Beta(A, B) and Lambda = A - (A + B) * X
'
' WHY THIS EXISTS
'   The factor of today rounds N = A + B, N * X and N * Y to one Double each
'   before the deviances see them. The deviance at a mean M changes by
'   (1 - A / M) times a change of M, so the three rounding errors enter to
'   first order at the cost of a few products, not of a pair route
'
' INPUTS
'   X
'     Argument
'
'   Y
'     Its complement
'
'   A
'     First shape
'
'   B
'     Second shape
'
'   Factor
'     Receives the common factor
'
'   Lambda
'     Receives A - (A + B) * X
'
' RETURNS
'   TRUE with both set; FALSE where a mean is too small for the error-free
'   product
'
' BEHAVIOR
'   - Takes the smaller of X and Y as given and the other as one minus it,
'     formed exactly
'   - Forms N, N * X and N * Y with their rounding errors
'   - Adds the two deviances keeping the error of the sum, and exponentiates
'     the large part and the small part apart
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   ExactSum, ExactMean, CarefulDeviance, PROB_StirlingError, PROB_TryExp
'
' NOTES
'   Lambda is exact to one rounding of its own size, because A and N * X
'   cancel without error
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
    Dim SmallLog            As Double          'The other terms of the logarithm
    Dim LargePart           As Double          'Exponential of the high part
    Dim SmallPart           As Double          'Exponential of the rest

'------------------------------------------------------------------------------
' FORM THE MEANS
'------------------------------------------------------------------------------
    'Take the smaller argument as given and the other as one minus it
        If X <= Y Then
            XH = X
            ExactSum 1#, -X, YH, YL
        Else
            YH = Y
            ExactSum 1#, -Y, XH, XL
        End If
    'Form the shape sum and the two means with their rounding errors
        ExactSum A, B, NH, NL
        ExactMean NH, NL, XH, XL, MXH, MXL
        ExactMean NH, NL, YH, YL, MYH, MYL
        If MXH < BFV_TINY_PRODUCT Or MYH < BFV_TINY_PRODUCT Then Exit Function

'------------------------------------------------------------------------------
' FORM THE LOGARITHM
'------------------------------------------------------------------------------
    'Add the deviances and keep the error of the sum
        ExactSum -CarefulDeviance(A, MXH, MXL), -CarefulDeviance(B, MYH, MYL), LogH, LogL
    'Add the terms that stay small
        SmallLog = 0.5 * Log(A * (B / NH)) - PROB_HALF_LOG_TWO_PI _
            - PROB_StirlingError(A) - PROB_StirlingError(B) + PROB_StirlingError(NH)
        SmallLog = SmallLog + LogL

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exponentiate the two parts
        If Not PROB_TryExp(LogH, LargePart) Then Exit Function
        If Not PROB_TryExp(SmallLog, SmallPart) Then Exit Function
        Factor = LargePart * SmallPart
    'Take Lambda from the smaller argument, whose mean is the sharper
        If X <= Y Then
            Lambda = (A - MXH) - MXL
        Else
            Lambda = (MYH - B) + MYL
        End If
        TryCarefulFactor = True

End Function

Private Function CarefulDeviance( _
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
'   Past a tenth the deviance of today is a difference of two terms several
'   times its size. The series holds to a half with a few more terms and
'   keeps its digits
'
' INPUTS
'   Shape
'     Observed part, positive
'
'   MeanH
'     Expected part, positive
'
'   MeanL
'     Rounding error of the expected part
'
' RETURNS
'   The deviance
'
' BEHAVIOR
'   - Below BFV_SERIES_LIMIT: the odd-power series of the library
'   - Beyond it: one logarithm of a ratio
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
'   deviance, and nothing cancels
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
        If Abs(Difference) < BFV_SERIES_LIMIT * SumParts Then
            V = Difference / SumParts
            V2 = V * V
            SumValue = Difference * V
            Ej = 2# * Shape * V
            For I = 1 To BFV_SERIES_TERMS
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
        CarefulDeviance = SumValue + MeanL * (1# - Shape / MeanH)

End Function

Private Function TryNewFraction( _
    ByVal A As Double, _
    ByVal B As Double, _
    ByVal X As Double, _
    ByVal Y As Double, _
    ByVal Lambda As Double, _
    ByVal Lentz As Boolean, _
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
'   taken from Lambda. The fraction of today starts from
'   1 - (A + B) * X / (A + 1), which cancels next to the change of
'   orientation
'
' INPUTS
'   A
'     First shape
'
'   B
'     Second shape
'
'   X
'     Argument, below (A + 1) / (A + B + 2)
'
'   Y
'     Its complement
'
'   Lambda
'     A - (A + B) * X
'
'   Lentz
'     TRUE for the product form of Lentz, FALSE for the recurrence
'
'   Result
'     Receives the value
'
' RETURNS
'   TRUE with Result set; FALSE when BFV_MAX_STEPS steps did not converge
'
' BEHAVIOR
'   - With D = A + 2 * N - 1 and R = N * (B - N) * X / D, step N adds
'       Alpha = ((A + N - 1) / D) * (A + B + N - 1) * X * R
'       Beta = N + R + ((A + N) / (D + 2)) * (Lambda + 1 + N * (1 + Y))
'   - The ratio (A + N) / (D + 2) serves step N and the next one
'   - The recurrence divides by each denominator, so nothing overflows
'   - Stops when a step changes the value by at most BFV_STOP, relatively
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   A. R. DiDonato and A. H. Morris, Algorithm 708, ACM Transactions on
'   Mathematical Software 18 (1992) 360-373; also NIST DLMF 8.17(v) for the
'   fraction of today. Written from the published coefficients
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
    Dim C                   As Double          'Lentz ratio of numerators
    Dim Change              As Double          'Lentz factor of one step
    Dim ScaleBy             As Double          'Reciprocal of the new denominator
    Dim NewValue            As Double          'Value after the step
    Dim Value               As Double          'Value before the step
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
        Value = Q0

'------------------------------------------------------------------------------
' ITERATE
'------------------------------------------------------------------------------
    'Add one pair of coefficients at each step
        For N = 1 To BFV_MAX_STEPS
            R = N * (B - N) * X / D
            Alpha = Ratio * ((ShapeSum + (N - 1#)) * X) * R
            D = D + 2#
            NextRatio = (A + N) / D
            Beta = N + R + NextRatio * (LambdaOne + N * OnePlusY)
            Ratio = NextRatio
            If Lentz Then
                Q0 = 1# / (Beta + Alpha * Q0)
                If N = 1 Then C = Beta Else C = Beta + Alpha / C
                Change = C * Q0
                Value = Value * Change
                If Abs(Change - 1#) <= BFV_STOP Then
                    Result = Value
                    TryNewFraction = True
                    Exit Function
                End If
            Else
                ScaleBy = 1# / (Beta + Alpha * Q0)
                NewValue = (Beta * P1 + Alpha * P0) * ScaleBy
                If Abs(NewValue - Value) <= BFV_STOP * NewValue Then
                    Result = NewValue
                    TryNewFraction = True
                    Exit Function
                End If
                P0 = P1 * ScaleBy
                Q0 = ScaleBy
                P1 = NewValue
                Value = NewValue
            End If
        Next N

End Function

Private Sub ExactSum( _
    ByVal A As Double, _
    ByVal B As Double, _
    ByRef S As Double, _
    ByRef E As Double)
'
'------------------------------------------------------------------------------
'                      SUM OF TWO DOUBLES WITH ITS ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Computes S + E = A + B exactly
'
' WHY THIS EXISTS
'   The library's own error-free sum is private to its module
'
' INPUTS
'   A
'     First addend
'
'   B
'     Second addend
'
'   S
'     Receives the rounded sum
'
'   E
'     Receives its error
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   The six operations of Knuth, one to a statement
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim V                   As Double          'Virtual addend
    Dim AV                  As Double          'Recovered A
    Dim AR                  As Double          'Roundoff of A
    Dim BR                  As Double          'Roundoff of B

'------------------------------------------------------------------------------
' FORM THE SUM
'------------------------------------------------------------------------------
    'Form the sum and recover what it lost
        S = A + B
        V = S - A
        AV = S - V
        AR = A - AV
        BR = B - V
        E = AR + BR

End Sub

Private Sub ExactMean( _
    ByVal NH As Double, _
    ByVal NL As Double, _
    ByVal XH As Double, _
    ByVal XL As Double, _
    ByRef MeanH As Double, _
    ByRef MeanL As Double)
'
'------------------------------------------------------------------------------
'           PRODUCT OF THE SHAPE SUM AND AN ARGUMENT WITH ITS ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Computes MeanH + MeanL = (NH + NL) * (XH + XL) to the last digits of the
'   low part
'
' WHY THIS EXISTS
'   The rounding error of this product is what the factor of today loses
'
' INPUTS
'   NH
'     Shape sum, high part
'
'   NL
'     Shape sum, low part
'
'   XH
'     Argument, high part
'
'   XL
'     Argument, low part
'
'   MeanH
'     Receives the rounded product
'
'   MeanL
'     Receives its error
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Dekker's split product of the high parts, then the two cross terms
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CN                  As Double          'Split multiple of NH
    Dim CX                  As Double          'Split multiple of XH
    Dim HN                  As Double          'High half of NH
    Dim HX                  As Double          'High half of XH
    Dim LN                  As Double          'Low half of NH
    Dim LX                  As Double          'Low half of XH
    Dim T                   As Double          'Working term
    Dim E                   As Double          'Accumulated error

'------------------------------------------------------------------------------
' FORM THE PRODUCT
'------------------------------------------------------------------------------
    'Split both factors and add the error of each partial product
        MeanH = NH * XH
        CN = 134217729# * NH
        CX = 134217729# * XH
        T = CN - NH
        HN = CN - T
        T = CX - XH
        HX = CX - T
        LN = NH - HN
        LX = XH - HX
        T = HN * HX
        E = T - MeanH
        T = HN * LX
        E = E + T
        T = LN * HX
        E = E + T
        T = LN * LX
        E = E + T
        T = NH * XL
        E = E + T
        T = NL * XH
        MeanL = E + T

End Sub

Private Function FromBits( _
    ByVal Text As String) _
    As Double
'
'------------------------------------------------------------------------------
'                             DOUBLE FROM ITS BITS
'------------------------------------------------------------------------------
' PURPOSE
'   The Double whose 64 bits are the 16 hexadecimal digits of Text
'
' WHY THIS EXISTS
'   The points sit one spacing apart; decimal text would move them
'
' INPUTS
'   Text
'     Sixteen hexadecimal digits, most significant first
'
' RETURNS
'   The Double
'
' BEHAVIOR
'   Fills the two words and reads them as one Double
'
' ERROR POLICY
'   An invalid text raises, and the export reports it
'
' DEPENDENCIES
'   BFV_Words, BFV_Number
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Words               As BFV_Words       'The two halves
    Dim Number              As BFV_Number      'The same eight bytes as a Double

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Fill the two words and read the Double
        Words.High = CLng("&H" & Left$(Text, 8))
        Words.Low = CLng("&H" & Mid$(Text, 9, 8))
        LSet Number = Words
        FromBits = Number.Value

End Function

Private Function ToBits( _
    ByVal X As Double) _
    As String
'
'------------------------------------------------------------------------------
'                               BITS OF A DOUBLE
'------------------------------------------------------------------------------
' PURPOSE
'   The 64 bits of X as 16 hexadecimal digits
'
' WHY THIS EXISTS
'   A result is compared to its last bit
'
' INPUTS
'   X
'     The Double
'
' RETURNS
'   Sixteen hexadecimal digits, most significant first
'
' BEHAVIOR
'   Reads the eight bytes as two words
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   BFV_Words, BFV_Number
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Words               As BFV_Words       'The two halves
    Dim Number              As BFV_Number      'The same eight bytes as a Double

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the two words of the Double
        Number.Value = X
        LSet Words = Number
        ToBits = Right$("00000000" & Hex$(Words.High), 8) & _
            Right$("00000000" & Hex$(Words.Low), 8)

End Function

Private Function Micro( _
    ByVal Us As Double) _
    As String
'
'------------------------------------------------------------------------------
'                        FORMAT A TIME IN MICROSECONDS
'------------------------------------------------------------------------------
' PURPOSE
'   A time in microseconds as text with three decimals and a point, whatever
'   the decimal separator of the host
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Format with three decimals and force the point
        Micro = Replace(Format$(Us, "0.000"), ",", ".")

End Function

Private Function ResolveGridPath( _
    ByVal FileName As String, _
    ByVal Title As String) _
    As String
'
'------------------------------------------------------------------------------
'                             LOCATE THE GRID FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Finds the grid file beside the workbook, or asks for it
'
' WHY THIS EXISTS
'   The runner places the grid beside the workbook; a workbook opened from a
'   synchronized folder reports a web address, and the file is then asked for
'
' INPUTS
'   FileName
'     Name of the grid file
'
'   Title
'     Title of the messages
'
' RETURNS
'   The path of the file, or an empty string when the picker was cancelled
'
' BEHAVIOR
'   - Returns the file beside the workbook when it is there
'   - Otherwise says so and opens a file picker
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   ThisWorkbook, Application.GetOpenFilename
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BookPath            As String          'Workbook folder
    Dim Candidate           As String          'Path next to the workbook
    Dim Picked              As Variant         'File-dialog result

'------------------------------------------------------------------------------
' LOOK BESIDE THE WORKBOOK
'------------------------------------------------------------------------------
    'Return the file next to the workbook when it is there
        BookPath = ThisWorkbook.Path
        If Len(BookPath) > 0 And LCase$(Left$(BookPath, 4)) <> "http" Then
            Candidate = BookPath & Application.PathSeparator & FileName
            If Len(Dir$(Candidate)) > 0 Then
                ResolveGridPath = Candidate
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' ASK FOR THE FILE
'------------------------------------------------------------------------------
    'Say why the file is asked for, then open the picker
        MsgBox "Could not locate " & FileName & " automatically " & _
            "(the workbook may be on OneDrive/SharePoint). Please select it.", _
            vbInformation, "Locate " & Title
        Picked = Application.GetOpenFilename( _
            FileFilter:=Title & " (*.csv),*.csv", _
            Title:="Select " & FileName)
    'Return the choice, or nothing when the picker was cancelled
        If VarType(Picked) = vbBoolean Then
            ResolveGridPath = vbNullString
        Else
            ResolveGridPath = CStr(Picked)
        End If

End Function
