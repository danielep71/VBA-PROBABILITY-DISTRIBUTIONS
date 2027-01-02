Attribute VB_Name = "M_STATS_PROBDIST_PRC"
Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_STATS_PROBDIST_PRC
'------------------------------------------------------------------------------
' PURPOSE
'   Measures the time per call of public probability functions at the
'   arguments of pair_route_cost_grid.csv, beta_inverse_cost_grid.csv and
'   beta_fraction_cost_grid.csv
'
' WHY THIS EXISTS
'   Several functions carry their large terms as pairs of Doubles (#498,
'   #501, #496, #504, #365, #495). The same grid is measured on the source of
'   before those rules and on the source of now, so the cost of the pair
'   routes is a measured figure and not an estimate
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Export_PairRouteCost fills the three measurement columns of the grid:
'     the calls timed, the microseconds per call and a note
'   - Export_BetaInversePolishCost does the same for the cost grid of the
'     second rule of #518, and Export_BetaFractionCost for that of #626
'   - Each row names a public function and up to four arguments
'
' ERROR POLICY
'   The export reports a failure in a message and leaves the grid as found
'
' DEPENDENCIES
'   The public K_STATS functions the grid names; kernel32 for the clock
'
' NOTES
'   ci/Export-ExcelGrids.ps1 runs the export on the runner as the study export
'   prc_cost; benchmark/pair_route_cost/analyze.py compares two exports. Only
'   public functions are called, so the module compiles against the source of
'   before the pair rules too
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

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
    Private Const PRC_MIN_SECONDS               As Double = 0.1        'Shortest round that is kept
    Private Const PRC_ROUNDS                    As Long = 3            'Rounds timed; the fastest is kept
    Private Const PRC_MAX_CALLS                 As Long = 67108864     'Largest repetition count of a round

    'The functions a row can name
    Private Const PRC_EMPTY                       As Long = 1   'The cost of the timing loop alone
    Private Const PRC_NORMALSTANDARD_CUMULATIVE   As Long = 2   'K_STATS_NormalStandard_Cumulative
    Private Const PRC_POISSON_PMF                 As Long = 3   'K_STATS_Poisson_PMF
    Private Const PRC_BINOMIAL_PMF                As Long = 4   'K_STATS_Binomial_PMF
    Private Const PRC_GAMMA_DENSITY               As Long = 5   'K_STATS_Gamma_Density
    Private Const PRC_BETA_DENSITY                As Long = 6   'K_STATS_Beta_Density
    Private Const PRC_F_DENSITY                   As Long = 7   'K_STATS_F_Density
    Private Const PRC_STUDENTT_DENSITY            As Long = 8   'K_STATS_StudentT_Density
    Private Const PRC_HYPERGEOMETRIC_PMF          As Long = 9   'K_STATS_Hypergeometric_PMF
    Private Const PRC_NEGATIVEBINOMIAL_PMF        As Long = 10  'K_STATS_NegativeBinomial_PMF
    Private Const PRC_GEOMETRIC_PMF               As Long = 11  'K_STATS_Geometric_PMF
    Private Const PRC_STUDENTT_SURVIVAL           As Long = 12  'K_STATS_StudentT_Survival
    Private Const PRC_BETA_CUMULATIVE             As Long = 13  'K_STATS_Beta_Cumulative
    Private Const PRC_BETA_SURVIVAL               As Long = 14  'K_STATS_Beta_Survival
    Private Const PRC_BINOMIAL_CUMULATIVE         As Long = 15  'K_STATS_Binomial_Cumulative
    Private Const PRC_BINOMIAL_SURVIVAL           As Long = 16  'K_STATS_Binomial_Survival
    Private Const PRC_NEGATIVEBINOMIAL_CUMULATIVE As Long = 17  'K_STATS_NegativeBinomial_Cumulative
    Private Const PRC_F_CUMULATIVE                As Long = 18  'K_STATS_F_Cumulative
    Private Const PRC_F_SURVIVAL                  As Long = 19  'K_STATS_F_Survival
    Private Const PRC_BETA_INVERSECUMULATIVE      As Long = 20  'K_STATS_Beta_InverseCumulative
    Private Const PRC_F_INVERSECUMULATIVE         As Long = 21  'K_STATS_F_InverseCumulative
    Private Const PRC_STUDENTT_INVERSECUMULATIVE  As Long = 22  'K_STATS_StudentT_InverseCumulative
    Private Const PRC_BINOMIAL_INVERSECUMULATIVE  As Long = 23  'K_STATS_Binomial_InverseCumulative
    Private Const PRC_NEGATIVEBINOMIAL_SURVIVAL   As Long = 24  'K_STATS_NegativeBinomial_Survival
    Private Const PRC_NEGBINOMIAL_INVERSE         As Long = 25  'K_STATS_NegativeBinomial_InverseCumulative


Public Sub Export_PairRouteCost()

'
'------------------------------------------------------------------------------
'                       EXPORT THE PAIR ROUTE COST GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the measurement columns of pair_route_cost_grid.csv
'
' WHY THIS EXISTS
'   The cost of the pair routes is measured on the runner, on the same grid
'   before and after the rules
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates pair_route_cost_grid.csv beside the workbook, or asks for it
'   - Times every row through ExportFile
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
'   None
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Time every row of the grid
        Filled = ExportFile("pair_route_cost_grid.csv", "Pair route cost", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Pair route cost complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Pair route cost"

End Sub

Public Sub Export_BetaInversePolishCost()

'
'------------------------------------------------------------------------------
'                      EXPORT THE BETA INVERSE COST GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the three measurement columns of beta_inverse_cost_grid.csv
'
' WHY THIS EXISTS
'   The second rule registered for the Beta inverse at small shapes (#518)
'   bounds the time per call; this grid times K_STATS_Beta_InverseCumulative
'   at 20 points of its holdout, before and after the change, with the
'   timing loop of the pair route cost study
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_inverse_cost_grid.csv beside the workbook, or asks for it
'   - Times every row through ExportFile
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
'   xbc_cost; benchmark/beta_inverse_pair_polish/judge.py reads the result
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Time every row of the grid
        Filled = ExportFile("beta_inverse_cost_grid.csv", "Beta inverse cost", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta inverse cost complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta inverse cost"

End Sub

Public Sub Export_BetaFractionCost()

'
'------------------------------------------------------------------------------
'                      EXPORT THE BETA FRACTION COST GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the three measurement columns of beta_fraction_cost_grid.csv
'
' WHY THIS EXISTS
'   The new fraction and factor of the incomplete beta (#626) serve the Beta,
'   F, Student t, Binomial and Negative binomial probabilities and their
'   inverses; this grid times them on ordinary and on far arguments, before
'   and after the change, with the timing loop of the pair route cost study
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_fraction_cost_grid.csv beside the workbook, or asks for it
'   - Times every row through ExportFile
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
'   xbf_cost; benchmark/beta_fraction_study/bf_study.py reads the result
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
    'Time every row of the grid
        Filled = ExportFile("beta_fraction_cost_grid.csv", "Beta fraction cost", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta fraction cost complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta fraction cost"

End Sub

Private Function ExportFile( _
    ByVal FileName As String, _
    ByVal Title As String, _
    ByRef Path As String) _
    As Long
'
'------------------------------------------------------------------------------
'                       TIME EVERY ROW OF THE GRID FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the measurement columns of the grid file, row by row
'
' WHY THIS EXISTS
'   The grid is the contract between the generator, the runner and the
'   analysis: the rows and their keys are written by the generator and only
'   the measurement columns are written here
'
' INPUTS
'   FileName
'     Name of the grid file
'
'   Title
'     Title of the messages
'
'   Path
'     Receives the path of the file written
'
' RETURNS
'   The number of rows written, or -1 when the file was not chosen or the
'   export failed
'
' BEHAVIOR
'   - Reads the whole file, times every data row, rewrites the file
'   - A row with fewer than ten fields is left as it is and not counted
'   - A row whose function is not known, or whose call returns an error, is
'     written with zero calls and the note ok=0
'
' ERROR POLICY
'   A failure is reported in a message and returns -1; the success is
'   reported by the caller
'
' DEPENDENCIES
'   ResolveGridPath, FunctionCode, TimeCall, Micro
'
' NOTES
'   Columns: point_id, class, function, arg1 to arg4, calls, us_per_call, note
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Lines()             As String          'File lines
    Dim Raw                 As String          'File contents
    Dim FileNum             As Integer         'Input file handle
    Dim OutNum              As Integer         'Output file handle
    Dim Cols                As Variant         'Split fields of one row
    Dim Calls               As Long            'Calls of the kept round
    Dim Us                  As Double          'Microseconds per call
    Dim OK                  As Boolean         'TRUE when the call returned a number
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
' TIME THE ROWS
'------------------------------------------------------------------------------
    'Row 0 is the header; time each data row with ten fields
        For I = 1 To UBound(Lines)
            If Len(Trim$(Lines(I))) > 0 Then
                Cols = Split(Lines(I), ",")
                If UBound(Cols) >= 9 Then
                    Us = TimeCall(FunctionCode(CStr(Cols(2))), Val(CStr(Cols(3))), _
                        Val(CStr(Cols(4))), Val(CStr(Cols(5))), Val(CStr(Cols(6))), _
                        Calls, OK)
                    Cols(7) = CStr(Calls)
                    Cols(8) = Micro(Us)
                    If OK Then
                        Cols(9) = "ok=1"
                    Else
                        Cols(9) = "ok=0"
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

Private Function FunctionCode( _
    ByVal FunctionName As String) _
    As Long
'
'------------------------------------------------------------------------------
'                           CODE OF A FUNCTION NAME
'------------------------------------------------------------------------------
' PURPOSE
'   The code of a function name of the grid, or zero for a name this module
'   does not know
'
' WHY THIS EXISTS
'   The name is compared once per row, not once per timed call
'
' INPUTS
'   FunctionName
'     Function name as the grid writes it, without the K_STATS_ prefix
'
' RETURNS
'   One of the PRC_ codes, or zero
'
' BEHAVIOR
'   Compares the name with each known function, case sensitively
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pick the code of the name
        Select Case FunctionName
            Case "Empty"
                FunctionCode = PRC_EMPTY
            Case "NormalStandard_Cumulative"
                FunctionCode = PRC_NORMALSTANDARD_CUMULATIVE
            Case "Poisson_PMF"
                FunctionCode = PRC_POISSON_PMF
            Case "Binomial_PMF"
                FunctionCode = PRC_BINOMIAL_PMF
            Case "Gamma_Density"
                FunctionCode = PRC_GAMMA_DENSITY
            Case "Beta_Density"
                FunctionCode = PRC_BETA_DENSITY
            Case "F_Density"
                FunctionCode = PRC_F_DENSITY
            Case "StudentT_Density"
                FunctionCode = PRC_STUDENTT_DENSITY
            Case "Hypergeometric_PMF"
                FunctionCode = PRC_HYPERGEOMETRIC_PMF
            Case "NegativeBinomial_PMF"
                FunctionCode = PRC_NEGATIVEBINOMIAL_PMF
            Case "Geometric_PMF"
                FunctionCode = PRC_GEOMETRIC_PMF
            Case "StudentT_Survival"
                FunctionCode = PRC_STUDENTT_SURVIVAL
            Case "Beta_Cumulative"
                FunctionCode = PRC_BETA_CUMULATIVE
            Case "Beta_Survival"
                FunctionCode = PRC_BETA_SURVIVAL
            Case "Binomial_Cumulative"
                FunctionCode = PRC_BINOMIAL_CUMULATIVE
            Case "Binomial_Survival"
                FunctionCode = PRC_BINOMIAL_SURVIVAL
            Case "NegativeBinomial_Cumulative"
                FunctionCode = PRC_NEGATIVEBINOMIAL_CUMULATIVE
            Case "F_Cumulative"
                FunctionCode = PRC_F_CUMULATIVE
            Case "F_Survival"
                FunctionCode = PRC_F_SURVIVAL
            Case "Beta_InverseCumulative"
                FunctionCode = PRC_BETA_INVERSECUMULATIVE
            Case "F_InverseCumulative"
                FunctionCode = PRC_F_INVERSECUMULATIVE
            Case "StudentT_InverseCumulative"
                FunctionCode = PRC_STUDENTT_INVERSECUMULATIVE
            Case "Binomial_InverseCumulative"
                FunctionCode = PRC_BINOMIAL_INVERSECUMULATIVE
            Case "NegativeBinomial_Survival"
                FunctionCode = PRC_NEGATIVEBINOMIAL_SURVIVAL
            Case "NegativeBinomial_InverseCumulative"
                FunctionCode = PRC_NEGBINOMIAL_INVERSE
            Case Else
                FunctionCode = 0
        End Select

End Function

Private Function TimeCall( _
    ByVal Code As Long, _
    ByVal A1 As Double, _
    ByVal A2 As Double, _
    ByVal A3 As Double, _
    ByVal A4 As Double, _
    ByRef Calls As Long, _
    ByRef OK As Boolean) _
    As Double
'
'------------------------------------------------------------------------------
'                    MICROSECONDS PER CALL OF ONE FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Microseconds per call of one function at its arguments
'
' WHY THIS EXISTS
'   One call is too short to time. The call is repeated, the count doubling,
'   until a round lasts long enough; further rounds at that count follow and
'   the fastest is kept, because what slows a round down is not the function
'
' INPUTS
'   Code
'     One of the PRC_ codes; zero returns at once
'
'   A1
'     First argument
'
'   A2
'     Second argument
'
'   A3
'     Third argument
'
'   A4
'     Fourth argument
'
'   Calls
'     Receives the repetitions of the kept round, or zero
'
'   OK
'     Receives TRUE when the call returned a number
'
' RETURNS
'   Microseconds per call, or zero when the code is zero or the call returned
'   an error
'
' BEHAVIOR
'   - One call comes first, so a function that returns an error is not
'     repeated
'   - The count doubles until a round takes PRC_MIN_SECONDS or reaches
'     PRC_MAX_CALLS
'   - PRC_ROUNDS rounds in all are timed at the final count; the fastest is
'     returned
'
' ERROR POLICY
'   Raises nothing of its own
'
' DEPENDENCIES
'   RunCall, QueryPerformanceCounter, QueryPerformanceFrequency
'
' NOTES
'   Every figure includes the cost of RunCall and of its Select Case. The
'   function Empty is that cost alone; the analysis subtracts it
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Frequency           As Currency        'Ticks of the clock per second
    Dim T0                  As Currency        'Clock at the start of a round
    Dim T1                  As Currency        'Clock at the end of a round
    Dim Elapsed             As Double          'Seconds of a round
    Dim Best                As Double          'Seconds of the fastest round
    Dim N                   As Long            'Repetitions of a round
    Dim K                   As Long            'Repetition index
    Dim Pass                As Long            'Round index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Clear the outputs and leave an unknown function
        Calls = 0
        OK = False
        If Code = 0 Then Exit Function
    'Read the clock rate and leave when the host has none
        QueryPerformanceFrequency Frequency
        If Frequency <= 0@ Then Exit Function

'------------------------------------------------------------------------------
' FIND THE REPETITION COUNT
'------------------------------------------------------------------------------
    'Double the count until a round lasts long enough
        N = 1
        Do
            QueryPerformanceCounter T0
            For K = 1 To N
                OK = RunCall(Code, A1, A2, A3, A4)
            Next K
            QueryPerformanceCounter T1
            If Not OK Then Exit Function
            Elapsed = CDbl(T1 - T0) / CDbl(Frequency)
            If Elapsed >= PRC_MIN_SECONDS Or N >= PRC_MAX_CALLS Then Exit Do
            N = N * 2
        Loop
        Best = Elapsed

'------------------------------------------------------------------------------
' TIME THE REMAINING ROUNDS
'------------------------------------------------------------------------------
    'Keep the fastest round at the final count
        For Pass = 2 To PRC_ROUNDS
            QueryPerformanceCounter T0
            For K = 1 To N
                OK = RunCall(Code, A1, A2, A3, A4)
            Next K
            QueryPerformanceCounter T1
            Elapsed = CDbl(T1 - T0) / CDbl(Frequency)
            If Elapsed < Best Then Best = Elapsed
        Next Pass

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the microseconds per call of the fastest round
        Calls = N
        TimeCall = Best / N * 1000000#

End Function

Private Function RunCall( _
    ByVal Code As Long, _
    ByVal A1 As Double, _
    ByVal A2 As Double, _
    ByVal A3 As Double, _
    ByVal A4 As Double) _
    As Boolean
'
'------------------------------------------------------------------------------
'                            CALL ONE FUNCTION ONCE
'------------------------------------------------------------------------------
' PURPOSE
'   Calls the public function a code names, once, at its arguments
'
' WHY THIS EXISTS
'   The timing loop needs one entry point whatever the function
'
' INPUTS
'   Code
'     One of the PRC_ codes
'
'   A1
'     First argument
'
'   A2
'     Second argument
'
'   A3
'     Third argument
'
'   A4
'     Fourth argument
'
' RETURNS
'   TRUE when the function returned a number; FALSE when it returned an
'   error value or the code is not known
'
' BEHAVIOR
'   - PRC_EMPTY calls nothing and returns TRUE
'   - Every other code calls its K_STATS function with as many arguments as
'     it takes
'
' ERROR POLICY
'   Raises nothing: the public functions return an error value
'
' DEPENDENCIES
'   The public K_STATS functions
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
    Dim Value               As Variant         'Result of the call

'------------------------------------------------------------------------------
' CALL THE FUNCTION
'------------------------------------------------------------------------------
    'Call the function the code names
        Select Case Code
            Case PRC_EMPTY
                RunCall = True
            Case PRC_NORMALSTANDARD_CUMULATIVE
                Value = K_STATS_NormalStandard_Cumulative(A1)
            Case PRC_POISSON_PMF
                Value = K_STATS_Poisson_PMF(A1, A2)
            Case PRC_BINOMIAL_PMF
                Value = K_STATS_Binomial_PMF(A1, A2, A3)
            Case PRC_GAMMA_DENSITY
                Value = K_STATS_Gamma_Density(A1, A2, A3)
            Case PRC_BETA_DENSITY
                Value = K_STATS_Beta_Density(A1, A2, A3)
            Case PRC_F_DENSITY
                Value = K_STATS_F_Density(A1, A2, A3)
            Case PRC_STUDENTT_DENSITY
                Value = K_STATS_StudentT_Density(A1, A2)
            Case PRC_HYPERGEOMETRIC_PMF
                Value = K_STATS_Hypergeometric_PMF(A1, A2, A3, A4)
            Case PRC_NEGATIVEBINOMIAL_PMF
                Value = K_STATS_NegativeBinomial_PMF(A1, A2, A3)
            Case PRC_GEOMETRIC_PMF
                Value = K_STATS_Geometric_PMF(A1, A2)
            Case PRC_STUDENTT_SURVIVAL
                Value = K_STATS_StudentT_Survival(A1, A2)
            Case PRC_BETA_CUMULATIVE
                Value = K_STATS_Beta_Cumulative(A1, A2, A3)
            Case PRC_BETA_SURVIVAL
                Value = K_STATS_Beta_Survival(A1, A2, A3)
            Case PRC_BINOMIAL_CUMULATIVE
                Value = K_STATS_Binomial_Cumulative(A1, A2, A3)
            Case PRC_BINOMIAL_SURVIVAL
                Value = K_STATS_Binomial_Survival(A1, A2, A3)
            Case PRC_NEGATIVEBINOMIAL_CUMULATIVE
                Value = K_STATS_NegativeBinomial_Cumulative(A1, A2, A3)
            Case PRC_F_CUMULATIVE
                Value = K_STATS_F_Cumulative(A1, A2, A3)
            Case PRC_F_SURVIVAL
                Value = K_STATS_F_Survival(A1, A2, A3)
            Case PRC_BETA_INVERSECUMULATIVE
                Value = K_STATS_Beta_InverseCumulative(A1, A2, A3)
            Case PRC_F_INVERSECUMULATIVE
                Value = K_STATS_F_InverseCumulative(A1, A2, A3)
            Case PRC_STUDENTT_INVERSECUMULATIVE
                Value = K_STATS_StudentT_InverseCumulative(A1, A2)
            Case PRC_BINOMIAL_INVERSECUMULATIVE
                Value = K_STATS_Binomial_InverseCumulative(A1, A2, A3)
            Case PRC_NEGATIVEBINOMIAL_SURVIVAL
                Value = K_STATS_NegativeBinomial_Survival(A1, A2, A3)
            Case PRC_NEGBINOMIAL_INVERSE
                Value = K_STATS_NegativeBinomial_InverseCumulative(A1, A2, A3)
            Case Else
                Exit Function
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Report whether a number came back
        If Code <> PRC_EMPTY Then RunCall = Not IsError(Value)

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
'   2026-12-01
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
'   2026-12-01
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
