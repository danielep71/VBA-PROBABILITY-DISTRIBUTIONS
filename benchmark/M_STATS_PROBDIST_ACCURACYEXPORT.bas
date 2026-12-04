Attribute VB_Name = "M_STATS_PROBDIST_ACCURACYEXPORT"
Option Explicit

'==============================================================================
' M_STATS_PROBDIST_ACCURACYEXPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Phase 2 of the reproducible accuracy harness. Reads the committed accuracy
'   grid, evaluates each library function at every grid point, and writes the
'   observed values back so compute_errors.py can measure the error against
'   the mpmath reference.
'
' WHY THIS EXISTS
'   The reference values are generated in Python (mpmath, 50 digits). The
'   library under test is VBA and can only be executed inside Excel. This macro
'   is the bridge: it fills the observed_vba column that Python cannot.
'
' WORKFLOW
'   1. The committed probability_accuracy_grid.csv is maintained by
'      promote_grid_rows.py / migrate_references.py
'      (generate_reference_values.py is report-only, #17).
'   2. Place probability_accuracy_grid.csv next to this workbook (or set the path
'      in ACCURACY_GRID_PATH) and run Export_Accuracy_Observations.
'   3. python compute_errors.py                    -> accuracy_summary.md
'
' GRID FORMAT (header row, then one row per evaluation)
'   function, vba_kernel, claim, metric, arg1, arg2, arg3, arg4, reference,
'   observed_vba, regime, evidence_set, expected_error
'
'   This macro reads function and arg1..arg4 and writes observed_vba (column
'   index 9). It never reads the reference column, so the observed side stays
'   independent of the value it will be compared against. It never reads or
'   writes expected_error (index 12); that column passes through unchanged.
'
' SCOPE
'   The rows whose evidence_set is "main grid", and since #499 the rows of the
'   four sets whose observations no other dispatch refreshes: delta_seam_study,
'   beta_f_unbalanced, beta_f_inverse and density_helpers. Rows of any other
'   evidence_set are left byte-for-byte untouched.
'
' ERROR POLICY
'   A function that returns a worksheet error (CVErr) or raises writes the token
'   ERROR into observed_vba; compute_errors.py treats a non-numeric observed
'   value as a failed point. Every row resets A1 - A4 to 0 before parsing; an
'   empty cell therefore passes 0, not the function's optional default, so a
'   row must supply every argument its function uses.
'
' DEPENDENCIES
'   - M_STATS_PROBDIST_SPECIALFUNCS (PROB_* kernels)
'   - M_STATS_PROBDIST_TFAMILY      (Student t, chi-square, F)
'   - M_STATS_PROBDIST_NORMALFAMILY (normal, standard normal, lognormal)
'   - M_STATS_PROBDIST_CONTINUOUS   (gamma, beta, exponential, Weibull, uniform)
'   - M_STATS_PROBDIST_DISCRETE     (six discrete families)
'
' UPDATED
'   2026-12-04
'==============================================================================

Private Const ACCURACY_GRID_PATH As String = ""        'Empty => same folder as the workbook


Public Sub Export_Accuracy_Observations()
    ExportAccuracy False
End Sub

Public Sub Export_Accuracy_MissingOnly()
'
'==============================================================================
' Export_Accuracy_MissingOnly
'------------------------------------------------------------------------------
' PURPOSE
'   Fills ONLY the rows whose observed_vba is still blank, leaving every
'   existing observation byte-for-byte untouched.
'
' WHY THIS EXISTS
'   Promoting new evidence rows must not recompute the observations already in
'   the grid. A full re-export would rewrite every main-grid observation, and
'   any difference - an Excel build change, a locale difference, a kernel edit
'   made since - would land silently in the same commit as the promotion,
'   making the diff impossible to attribute. This mode makes the promotion
'   diff contain exactly the promoted rows.
'==============================================================================
'
    ExportAccuracy True
End Sub

Private Sub ExportAccuracy(ByVal MissingOnly As Boolean)

'
'------------------------------------------------------------------------------
'                            FILL THE ACCURACY GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the observed_vba column of the accuracy grid in place.
'
' WHY THIS EXISTS
'   The two public entry points differ only in whether a filled cell is
'   evaluated again; this procedure does the work for both.
'
' INPUTS
'   MissingOnly
'     True fills only blank observed_vba cells (Export_Accuracy_MissingOnly)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the whole file and normalizes line endings before splitting, so
'     LF-only, CR-only and CRLF grids all parse. VBA Line Input is
'     CR-delimited and would swallow an entire LF-only file (.gitattributes
'     stores *.csv as eol=lf) as a single line, silently writing nothing.
'   - Owns the rows of the main grid and of the four sets of #499
'     (delta_seam_study, beta_f_unbalanced, beta_f_inverse, density_helpers);
'     maps Lognormal_ParametersFromMeanStdDev to the parameter its regime names
'   - Evaluates every row it owns through EvaluateOne and writes the grid back
'
' ERROR POLICY
'   Any failure closes the handle and reports once; the grid is left as found.
'
' DEPENDENCIES
'   ResolveGridPath, ParseDouble, EvaluateOne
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
    Dim Path                As String          'Resolved grid path
    Dim Lines()             As String          'File lines
    Dim Raw                 As String          'File contents
    Dim FileNo              As Integer         'File handle
    Dim I                   As Long            'Row index
    Dim Cols                As Variant         'Split fields of one row
    Dim FuncName            As String          'Function under test
    Dim Regime              As String          'Regime column of the row
    Dim Sep                 As String          'Field separator
    Dim Observed            As String          'Observed value token
    Dim A1                  As Double          'Parsed argument 1
    Dim A2                  As Double          'Parsed argument 2
    Dim A3                  As Double          'Parsed argument 3
    Dim A4                  As Double          'Parsed argument 4
    Dim HasA1               As Boolean         'arg1 present in the row
    Dim HasA2               As Boolean         'arg2 present in the row
    Dim HasA3               As Boolean         'arg3 present in the row
    Dim HasA4               As Boolean         'arg4 present in the row

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report any failure once and leave the grid as found
        On Error GoTo Err_Handler
    'Resolve the grid path (robust to OneDrive / SharePoint, where
    'ThisWorkbook.Path returns an http URL that Open cannot use)
        Path = ResolveGridPath()
        If Len(Path) = 0 Then Exit Sub          'User cancelled the picker
    'Read the whole file
        FileNo = FreeFile
        Open Path For Input As #FileNo
        Raw = Input$(LOF(FileNo), FileNo)
        Close #FileNo
    'Normalize line endings and split
        Raw = Replace(Raw, vbCrLf, vbLf)
        Raw = Replace(Raw, vbCr, vbLf)
        Lines = Split(Raw, vbLf)
        Sep = ","

'------------------------------------------------------------------------------
' EVALUATE EACH ROW
'------------------------------------------------------------------------------
    'Row 0 is the header; data starts at row 1
        For I = 1 To UBound(Lines)
            If Len(Trim$(Lines(I))) = 0 Then GoTo ContinueRow

            Cols = Split(Lines(I), Sep)
            If UBound(Cols) < 11 Then GoTo ContinueRow

            'This macro owns the main grid and the four sets that no other
            'dispatch refreshes (#499); rows of any other evidence_set are
            'left byte-for-byte untouched
            Select Case Trim$(Cols(11))
                Case "main grid", "delta_seam_study", "beta_f_unbalanced", _
                     "beta_f_inverse", "density_helpers"
                Case Else
                    GoTo ContinueRow
            End Select

            'Blank-only mode: never touch a cell that already holds an
            'observation, so a promotion diff carries only the promoted rows.
            If MissingOnly Then
                If Len(Trim$(Cols(9))) > 0 Then GoTo ContinueRow
            End If

            FuncName = Trim$(Cols(0))
            Regime = Trim$(Cols(10))

            'The lognormal parameters return two values; the regime names the
            'one the row claims
            If FuncName = "Lognormal_ParametersFromMeanStdDev" Then
                If Regime = "param_stddevlog" Then
                    FuncName = "Lognormal_ParamStdDevLog"
                Else
                    FuncName = "Lognormal_ParamMeanLog"
                End If
            End If

            'Reset every argument, so an empty cell passes 0 and can never
            'carry over the previous row's value
            A1 = 0#
            A2 = 0#
            A3 = 0#
            A4 = 0#

            HasA1 = (Len(Trim$(Cols(4))) > 0)
            HasA2 = (Len(Trim$(Cols(5))) > 0)
            HasA3 = (Len(Trim$(Cols(6))) > 0)
            HasA4 = (Len(Trim$(Cols(7))) > 0)
            If HasA1 Then A1 = ParseDouble(Cols(4))
            If HasA2 Then A2 = ParseDouble(Cols(5))
            If HasA3 Then A3 = ParseDouble(Cols(6))
            If HasA4 Then A4 = ParseDouble(Cols(7))

            Observed = EvaluateOne(FuncName, A1, A2, A3, A4, HasA2, HasA3, HasA4)

            'Rebuild the row with observed_vba filled (column index 9 in the
            '13-column arg4 schema; expected_error at index 12 is untouched)
            Cols(9) = Observed
            Lines(I) = Join(Cols, Sep)
ContinueRow:
        Next I

'------------------------------------------------------------------------------
' WRITE BACK
'------------------------------------------------------------------------------
    'Write every line back, without a trailing empty line
        FileNo = FreeFile
        Open Path For Output As #FileNo
        For I = 0 To UBound(Lines)
            If I < UBound(Lines) Or Len(Lines(I)) > 0 Then Print #FileNo, Lines(I)
        Next I
        Close #FileNo
    'Report the file written
        MsgBox "Accuracy observations written to:" & vbCrLf & Path & vbCrLf & vbCrLf & _
            "Now run:  python compute_errors.py", vbInformation, "Accuracy export complete"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Close the handle and report the failure
        On Error Resume Next
        Close #FileNo
        MsgBox "Accuracy export failed: " & Err.Description, vbExclamation

End Sub

Public Sub Export_ExcelEnvironment()
'
'==============================================================================
' Export_ExcelEnvironment
'------------------------------------------------------------------------------
' PURPOSE
'   Writes benchmark/excel_environment.json with the Excel version, build and
'   Office bitness of the machine performing the export.
'
' WHY THIS EXISTS
'   The observation manifest is meant to record the full provenance of every
'   measurement, but the environment fields were being written as "unrecorded"
'   because nothing supplied them. write_manifest.py reads this file, so the
'   environment is captured from Excel itself instead of typed by hand.
'
' BEHAVIOR
'   Writes next to probability_accuracy_grid.csv, reusing ResolveGridPath so the
'   OneDrive/SharePoint fallbacks apply. Run once per machine, and again after
'   an Office update, before running write_manifest.py.
'
' NOTE
'   Application.Version is the file-format version ("16.0") and Application.Build
'   the build number; the channel version shown in File > Account (for example
'   2606) is not exposed to VBA. Pass --excel-version to write_manifest.py when
'   that specific label is wanted.
'
' ERROR POLICY
'   Reports failures through a message box; the file handle is always closed.
'
' DEPENDENCIES
'   - ResolveGridPath
'
' UPDATED
'   2026-07-29
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim GridPath            As String          'Resolved grid location
    Dim Path                As String          'Environment file to write
    Dim Bitness             As String          'Office bitness, 32 or 64
    Dim FileNo              As Integer         'Output file handle
'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    On Error GoTo Err_Handler

    FileNo = 0
'------------------------------------------------------------------------------
' RESOLVE THE TARGET PATH
'------------------------------------------------------------------------------
    GridPath = ResolveGridPath()

    If Len(GridPath) = 0 Then
        Exit Sub
    End If

    Path = Left$(GridPath, InStrRev(GridPath, Application.PathSeparator)) & _
           "excel_environment.json"
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    #If Win64 Then
        Bitness = "64"
    #Else
        Bitness = "32"
    #End If
'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    FileNo = FreeFile
    Open Path For Output As #FileNo
    Print #FileNo, "{"
    Print #FileNo, "  ""excel_version"": """ & Application.Version & ""","
    Print #FileNo, "  ""excel_build"": """ & CStr(Application.Build) & ""","
    Print #FileNo, "  ""office_bitness"": """ & Bitness & """"
    Print #FileNo, "}"
    Close #FileNo

    MsgBox "Excel environment written to:" & vbCrLf & Path & vbCrLf & vbCrLf & _
           "Now run:  python write_manifest.py", vbInformation, _
           "Environment export complete"
    Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    On Error Resume Next
    If FileNo <> 0 Then Close #FileNo
    MsgBox "Environment export failed: " & Err.Description, vbExclamation
End Sub

Private Function ResolveGridPath() As String
'
'==============================================================================
' ResolveGridPath
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a usable LOCAL path to probability_accuracy_grid.csv, or an empty
'   string if the user cancels.
'
' WHY THIS EXISTS
'   ThisWorkbook.Path returns an http(s) URL when the workbook lives on OneDrive
'   or SharePoint, and VBA's Open statement cannot read a URL. This resolver
'   prefers an explicit local path, then the workbook folder only when that is a
'   real local path containing the file, and finally falls back to a file picker.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Candidate           As String          'Path being tested
    Dim BookPath            As String          'Workbook folder
    Dim Picked              As Variant         'File-dialog result
'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    '1. Explicit constant wins when it points at a real file
        If Len(ACCURACY_GRID_PATH) > 0 Then
            If Len(Dir$(ACCURACY_GRID_PATH)) > 0 Then
                ResolveGridPath = ACCURACY_GRID_PATH
                Exit Function
            End If
        End If

    '2. Workbook folder, but only if it is a LOCAL path (URLs start with http)
        BookPath = ThisWorkbook.Path
        If Len(BookPath) > 0 And LCase$(Left$(BookPath, 4)) <> "http" Then
            Candidate = BookPath & Application.PathSeparator & "probability_accuracy_grid.csv"
            If Len(Dir$(Candidate)) > 0 Then
                ResolveGridPath = Candidate
                Exit Function
            End If
        End If

    '3. Ask the user to locate the file
        MsgBox "Could not locate probability_accuracy_grid.csv automatically " & _
               "(the workbook may be on OneDrive/SharePoint). Please select it.", _
               vbInformation, "Locate accuracy grid"
        Picked = Application.GetOpenFilename( _
            FileFilter:="Accuracy grid (*.csv),*.csv", _
            Title:="Select probability_accuracy_grid.csv")

        If VarType(Picked) = vbBoolean Then
            ResolveGridPath = vbNullString
        Else
            ResolveGridPath = CStr(Picked)
        End If
End Function

Private Function EvaluateOne( _
    ByVal FuncName As String, _
    ByVal A1 As Double, _
    ByVal A2 As Double, _
    ByVal A3 As Double, _
    ByVal A4 As Double, _
    ByVal HasA2 As Boolean, _
    ByVal HasA3 As Boolean, _
    ByVal HasA4 As Boolean) _
    As String
'
'------------------------------------------------------------------------------
'                            EVALUATE ONE GRID ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Dispatches one grid row to its library function and returns a string token:
'   a full-precision number on success, or ERROR on any worksheet error.
'
' WHY THIS EXISTS
'   One function per grid name keeps the read loop free of dispatch logic.
'
' INPUTS
'   FuncName
'     Contract function name from the grid
'   A1
'     Parsed argument 1; an unused position arrives as 0
'   A2
'     Parsed argument 2; an unused position arrives as 0
'   A3
'     Parsed argument 3; an unused position arrives as 0
'   A4
'     Parsed argument 4; an unused position arrives as 0
'   HasA2
'     Whether argument 2 was present in the row
'   HasA3
'     Whether argument 3 was present in the row
'   HasA4
'     Whether argument 4 was present in the row
'
' RETURNS
'   Full-precision hi;lo token, or the literal ERROR.
'
' BEHAVIOR
'   - Calls the function the row names
'   - Returns ERROR for an unknown name or a worksheet-error result
'
' ERROR POLICY
'   Any runtime error is recorded as ERROR
'
' DEPENDENCIES
'   The K_STATS_ and PROB_ functions of the library; FormatFullPrecision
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
    Dim V                   As Variant         'Raw function result

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record any runtime error as ERROR
        On Error GoTo Err_Handler

'------------------------------------------------------------------------------
' DISPATCH
'------------------------------------------------------------------------------
    'Call the function the row names
        Select Case FuncName
            'Special-function kernels
            Case "LogGamma"
                V = PROB_LogGamma(A1)
            Case "LogGammaHalfDiff"
                V = PROB_LogGammaHalfDiff(A1)
            Case "StirlingError"
                V = PROB_StirlingError(A1)
            Case "LogChoose"
                V = PROB_LogChoose(A1, A2)

            'Student t
            Case "StudentT_Density"
                V = K_STATS_StudentT_Density(A1, A2)
            Case "StudentT_Cumulative"
                V = K_STATS_StudentT_Cumulative(A1, A2)
            Case "StudentT_Survival"
                V = K_STATS_StudentT_Survival(A1, A2)
            Case "StudentT_InverseCumulative"
                V = K_STATS_StudentT_InverseCumulative(A1, A2)

            'Chi-square
            Case "ChiSquare_Cumulative"
                V = K_STATS_ChiSquare_Cumulative(A1, A2)
            Case "ChiSquare_Survival"
                V = K_STATS_ChiSquare_Survival(A1, A2)
            Case "ChiSquare_InverseCumulative"
                V = K_STATS_ChiSquare_InverseCumulative(A1, A2)
            Case "ChiSquare_Density"
                V = K_STATS_ChiSquare_Density(A1, A2)

            'F
            Case "F_Cumulative"
                V = K_STATS_F_Cumulative(A1, A2, A3)
            Case "F_Survival"
                V = K_STATS_F_Survival(A1, A2, A3)
            Case "F_InverseCumulative"
                V = K_STATS_F_InverseCumulative(A1, A2, A3)

            'Standard normal
            Case "NormalStandard_Density"
                V = K_STATS_NormalStandard_Density(A1)
            Case "NormalStandard_Cumulative"
                V = K_STATS_NormalStandard_Cumulative(A1)
            Case "NormalStandard_Survival"
                V = K_STATS_NormalStandard_Survival(A1)
            Case "NormalStandard_InverseCumulative"
                V = K_STATS_NormalStandard_InverseCumulative(A1)
            Case "NormalStandard_InverseSurvival"
                V = K_STATS_NormalStandard_InverseSurvival(A1)
            Case "NormalStandard_InverseCumulativeFast"
                V = K_STATS_NormalStandard_InverseCumulativeFast(A1)
            Case "NormalStandard_IntervalProbability"
                V = K_STATS_NormalStandard_IntervalProbability(A1, A2)

            'Normal
            Case "Normal_Density"
                V = K_STATS_Normal_Density(A1, A2, A3)
            Case "Normal_Cumulative"
                V = K_STATS_Normal_Cumulative(A1, A2, A3)
            Case "Normal_Survival"
                V = K_STATS_Normal_Survival(A1, A2, A3)
            Case "Normal_InverseCumulative"
                V = K_STATS_Normal_InverseCumulative(A1, A2, A3)
            Case "Normal_InverseSurvival"
                V = K_STATS_Normal_InverseSurvival(A1, A2, A3)
            Case "Normal_ZScore"
                V = K_STATS_Normal_ZScore(A1, A2, A3)

            'Lognormal
            Case "Lognormal_Density"
                V = K_STATS_Lognormal_Density(A1, A2, A3)
            Case "Lognormal_Cumulative"
                V = K_STATS_Lognormal_Cumulative(A1, A2, A3)
            Case "Lognormal_Survival"
                V = K_STATS_Lognormal_Survival(A1, A2, A3)
            Case "Lognormal_InverseCumulative"
                V = K_STATS_Lognormal_InverseCumulative(A1, A2, A3)
            Case "Lognormal_InverseSurvival"
                V = K_STATS_Lognormal_InverseSurvival(A1, A2, A3)
            Case "Lognormal_Mean"
                V = K_STATS_Lognormal_Mean(A1, A2)
            Case "Lognormal_Variance"
                V = K_STATS_Lognormal_Variance(A1, A2)
            Case "Lognormal_StdDev"
                V = K_STATS_Lognormal_StdDev(A1, A2)
            Case "Lognormal_ParamMeanLog"
                V = ExtractParam(A1, A2, 1)
            Case "Lognormal_ParamStdDevLog"
                V = ExtractParam(A1, A2, 2)

            'Gamma
            Case "Gamma_Density"
                V = K_STATS_Gamma_Density(A1, A2, A3)
            Case "Gamma_Cumulative"
                V = K_STATS_Gamma_Cumulative(A1, A2, A3)
            Case "Gamma_Survival"
                V = K_STATS_Gamma_Survival(A1, A2, A3)
            Case "Gamma_InverseCumulative"
                V = K_STATS_Gamma_InverseCumulative(A1, A2, A3)
            Case "Gamma_Mean"
                V = K_STATS_Gamma_Mean(A1, A2)
            Case "Gamma_Variance"
                V = K_STATS_Gamma_Variance(A1, A2)
            Case "Gamma_StdDev"
                V = K_STATS_Gamma_StdDev(A1, A2)

            'Beta
            Case "Beta_Density"
                V = K_STATS_Beta_Density(A1, A2, A3)
            Case "Beta_Cumulative"
                V = K_STATS_Beta_Cumulative(A1, A2, A3)
            Case "Beta_Survival"
                V = K_STATS_Beta_Survival(A1, A2, A3)
            Case "Beta_InverseCumulative"
                V = K_STATS_Beta_InverseCumulative(A1, A2, A3)
            Case "Beta_Mean"
                V = K_STATS_Beta_Mean(A1, A2)
            Case "Beta_Variance"
                V = K_STATS_Beta_Variance(A1, A2)
            Case "Beta_StdDev"
                V = K_STATS_Beta_StdDev(A1, A2)

            'Exponential
            Case "Exponential_Density"
                V = K_STATS_Exponential_Density(A1, A2)
            Case "Exponential_Cumulative"
                V = K_STATS_Exponential_Cumulative(A1, A2)
            Case "Exponential_Survival"
                V = K_STATS_Exponential_Survival(A1, A2)
            Case "Exponential_InverseCumulative"
                V = K_STATS_Exponential_InverseCumulative(A1, A2)

            'Weibull
            Case "Weibull_Density"
                V = K_STATS_Weibull_Density(A1, A2, A3)
            Case "Weibull_Cumulative"
                V = K_STATS_Weibull_Cumulative(A1, A2, A3)
            Case "Weibull_Survival"
                V = K_STATS_Weibull_Survival(A1, A2, A3)
            Case "Weibull_InverseCumulative"
                V = K_STATS_Weibull_InverseCumulative(A1, A2, A3)
            Case "Weibull_Mean"
                V = K_STATS_Weibull_Mean(A1, A2)
            Case "Weibull_Variance"
                V = K_STATS_Weibull_Variance(A1, A2)
            Case "Weibull_StdDev"
                V = K_STATS_Weibull_StdDev(A1, A2)

            'Uniform (continuous)
            Case "Uniform_Density"
                V = K_STATS_Uniform_Density(A1, A2, A3)
            Case "Uniform_Cumulative"
                V = K_STATS_Uniform_Cumulative(A1, A2, A3)
            Case "Uniform_Survival"
                V = K_STATS_Uniform_Survival(A1, A2, A3)
            Case "Uniform_InverseCumulative"
                V = K_STATS_Uniform_InverseCumulative(A1, A2, A3)

            'Binomial
            Case "Binomial_PMF"
                V = K_STATS_Binomial_PMF(A1, A2, A3)
            Case "Binomial_LogPMF"
                V = K_STATS_Binomial_LogPMF(A1, A2, A3)
            Case "Binomial_Cumulative"
                V = K_STATS_Binomial_Cumulative(A1, A2, A3)
            Case "Binomial_Survival"
                V = K_STATS_Binomial_Survival(A1, A2, A3)
            Case "Binomial_InverseCumulative"
                V = K_STATS_Binomial_InverseCumulative(A1, A2, A3)
            Case "Binomial_Mean"
                V = K_STATS_Binomial_Mean(A1, A2)
            Case "Binomial_Variance"
                V = K_STATS_Binomial_Variance(A1, A2)
            Case "Binomial_StdDev"
                V = K_STATS_Binomial_StdDev(A1, A2)

            'Poisson
            Case "Poisson_PMF"
                V = K_STATS_Poisson_PMF(A1, A2)
            Case "Poisson_LogPMF"
                V = K_STATS_Poisson_LogPMF(A1, A2)
            Case "Poisson_Cumulative"
                V = K_STATS_Poisson_Cumulative(A1, A2)
            Case "Poisson_Survival"
                V = K_STATS_Poisson_Survival(A1, A2)
            Case "Poisson_InverseCumulative"
                V = K_STATS_Poisson_InverseCumulative(A1, A2)
            Case "Poisson_Mean"
                V = K_STATS_Poisson_Mean(A1)
            Case "Poisson_Variance"
                V = K_STATS_Poisson_Variance(A1)
            Case "Poisson_StdDev"
                V = K_STATS_Poisson_StdDev(A1)

            'Geometric
            Case "Geometric_PMF"
                V = K_STATS_Geometric_PMF(A1, A2)
            Case "Geometric_LogPMF"
                V = K_STATS_Geometric_LogPMF(A1, A2)
            Case "Geometric_Cumulative"
                V = K_STATS_Geometric_Cumulative(A1, A2)
            Case "Geometric_Survival"
                V = K_STATS_Geometric_Survival(A1, A2)
            Case "Geometric_InverseCumulative"
                V = K_STATS_Geometric_InverseCumulative(A1, A2)
            Case "Geometric_Mean"
                V = K_STATS_Geometric_Mean(A1)
            Case "Geometric_Variance"
                V = K_STATS_Geometric_Variance(A1)
            Case "Geometric_StdDev"
                V = K_STATS_Geometric_StdDev(A1)

            'Negative binomial
            Case "NegativeBinomial_PMF"
                V = K_STATS_NegativeBinomial_PMF(A1, A2, A3)
            Case "NegativeBinomial_LogPMF"
                V = K_STATS_NegativeBinomial_LogPMF(A1, A2, A3)
            Case "NegativeBinomial_Cumulative"
                V = K_STATS_NegativeBinomial_Cumulative(A1, A2, A3)
            Case "NegativeBinomial_Survival"
                V = K_STATS_NegativeBinomial_Survival(A1, A2, A3)
            Case "NegativeBinomial_InverseCumulative"
                V = K_STATS_NegativeBinomial_InverseCumulative(A1, A2, A3)
            Case "NegativeBinomial_Mean"
                V = K_STATS_NegativeBinomial_Mean(A1, A2)
            Case "NegativeBinomial_Variance"
                V = K_STATS_NegativeBinomial_Variance(A1, A2)
            Case "NegativeBinomial_StdDev"
                V = K_STATS_NegativeBinomial_StdDev(A1, A2)

            'Hypergeometric
            Case "Hypergeometric_PMF"
                V = K_STATS_Hypergeometric_PMF(A1, A2, A3, A4)
            Case "Hypergeometric_LogPMF"
                V = K_STATS_Hypergeometric_LogPMF(A1, A2, A3, A4)
            Case "Hypergeometric_Cumulative"
                V = K_STATS_Hypergeometric_Cumulative(A1, A2, A3, A4)
            Case "Hypergeometric_Survival"
                V = K_STATS_Hypergeometric_Survival(A1, A2, A3, A4)
            Case "Hypergeometric_InverseCumulative"
                V = K_STATS_Hypergeometric_InverseCumulative(A1, A2, A3, A4)
            Case "Hypergeometric_Mean"
                V = K_STATS_Hypergeometric_Mean(A1, A2, A3)
            Case "Hypergeometric_Variance"
                V = K_STATS_Hypergeometric_Variance(A1, A2, A3)
            Case "Hypergeometric_StdDev"
                V = K_STATS_Hypergeometric_StdDev(A1, A2, A3)

            'Discrete uniform
            Case "DiscreteUniform_PMF"
                V = K_STATS_DiscreteUniform_PMF(A1, A2, A3)
            Case "DiscreteUniform_LogPMF"
                V = K_STATS_DiscreteUniform_LogPMF(A1, A2, A3)
            Case "DiscreteUniform_Cumulative"
                V = K_STATS_DiscreteUniform_Cumulative(A1, A2, A3)
            Case "DiscreteUniform_Survival"
                V = K_STATS_DiscreteUniform_Survival(A1, A2, A3)
            Case "DiscreteUniform_InverseCumulative"
                V = K_STATS_DiscreteUniform_InverseCumulative(A1, A2, A3)
            Case "DiscreteUniform_Mean"
                V = K_STATS_DiscreteUniform_Mean(A1, A2)
            Case "DiscreteUniform_Variance"
                V = K_STATS_DiscreteUniform_Variance(A1, A2)
            Case "DiscreteUniform_StdDev"
                V = K_STATS_DiscreteUniform_StdDev(A1, A2)

            'Kernels and helpers of the four sets of #499 (delta_seam_study,
            'beta_f_unbalanced, beta_f_inverse, density_helpers), which this
            'exporter fills since that issue, and of main-grid rows
            Case "PROB_LogBeta"
                V = PROB_LogBeta(A1, A2)
            Case "LogGamma1p"
                V = EvaluateLogGamma1p(A1)
            Case "F_Density"
                V = K_STATS_F_Density(A1, A2, A3)
            Case "LogGammaDelta"
                V = PROB_LogGammaDelta(A1, A2)
            Case "Normal_IntervalProbability"
                V = K_STATS_Normal_IntervalProbability(A1, A2, 0#, A3)

            Case Else
                EvaluateOne = "ERROR"
                Exit Function
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'A worksheet-error Variant is a failed point
        If IsError(V) Then
            EvaluateOne = "ERROR"
            Exit Function
        End If
    'Full-precision, locale-independent decimal
        EvaluateOne = FormatFullPrecision(CDbl(V))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    'Record the failure as ERROR
        EvaluateOne = "ERROR"

End Function

Private Function EvaluateLogGamma1p( _
    ByVal X As Double) _
    As Variant
'
'==============================================================================
' EvaluateLogGamma1p
'------------------------------------------------------------------------------
' PURPOSE
'   Adapts the Try-style PROB_TryLogGamma1p to the exporter's Variant contract.
'
' WHY THIS EXISTS
'   PROB_TryLogGamma1p returns a Boolean and delivers its value through a ByRef
'   argument. Writing that Boolean into observed_vba would record True or False
'   where a number belongs, so the failure is mapped to CVErr(xlErrNum) and the
'   success to the Double, exactly as a K_STATS_ surface would report them.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result              As Double          'Kernel result
    Dim FailMsg             As String          'Kernel diagnostic

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Map a FALSE return to the numeric-error code the grid expects
        If Not PROB_TryLogGamma1p(X, Result, FailMsg) Then
            EvaluateLogGamma1p = CVErr(xlErrNum)
            Exit Function
        End If

        EvaluateLogGamma1p = Result
End Function

Private Function ExtractParam( _
    ByVal Mean As Double, _
    ByVal StdDev As Double, _
    ByVal Which As Long) _
    As Variant
'
'==============================================================================
' ExtractParam
'------------------------------------------------------------------------------
' PURPOSE
'   Calls K_STATS_Lognormal_ParametersFromMeanStdDev (which returns a 1x2 array)
'   and returns element Which (1 = MeanLog, 2 = StdDevLog), so each output can be
'   measured as its own grid row.
'
' NOTE
'   Retained for the Lognormal_ParamMeanLog / Lognormal_ParamStdDevLog cases.
'   Those grid rows were removed as obsolete names, so this path is currently
'   unreachable; the live rows use Lognormal_ParametersFromMeanStdDev with a
'   regime and are owned by the density_helpers harness.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim R                   As Variant         'Parameter array
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    R = K_STATS_Lognormal_ParametersFromMeanStdDev(Mean, StdDev)
    If IsError(R) Then
        ExtractParam = CVErr(xlErrNum)
        Exit Function
    End If

    ExtractParam = R(LBound(R, 1), LBound(R, 2) + Which - 1)
End Function

Private Function ParseDouble(ByVal Text As String) As Double
'
'==============================================================================
' ParseDouble
'------------------------------------------------------------------------------
' PURPOSE
'   Parses a grid number written with a US decimal point, independent of the
'   local list/decimal separators.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim S                   As String          'Cleaned token
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    S = Trim$(Text)
    S = Replace(S, ",", ".")                   'Guard against a stray locale comma
    ParseDouble = Val(S)                       'Val always reads "." as decimal
End Function

Private Function FormatFullPrecision(ByVal X As Double) As String
'
'==============================================================================
' FormatFullPrecision
'------------------------------------------------------------------------------
' PURPOSE
'   Renders a Double as a two-part sum "hi;lo", where hi and lo are each written
'   to 15 significant digits (the most VBA emits reliably) and hi + lo, summed
'   in Double precision on the Python side, reproduces the original Double
'   exactly. This removes the ~15-digit export floor without asking VBA to write
'   more digits than it can.
'
' WHY TWO PARTS
'   Format$, Str$ and CDec all cap a Double at about 15 significant digits, which
'   is coarser than several published accuracy claims. Writing hi (the value to
'   15 digits) and lo (the exact residual X - hi, also to 15 digits) lets the
'   analysis recover the full Double: lo carries the low-order bits hi dropped.
'   compute_errors.py sums the parts.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim HiStr               As String          'Value to 15 significant digits
    Dim Hi                  As Double          'The Double that HiStr denotes
    Dim Lo                  As Double          'Exact residual X - Hi
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    If X = 0# Then
        FormatFullPrecision = "0E+000;0E+000"
        Exit Function
    End If

    HiStr = Fmt15(X)
    Hi = Val(HiStr)                            'Val is locale-independent; CDbl is not
    Lo = X - Hi

    FormatFullPrecision = HiStr & ";" & Fmt15(Lo)
End Function

Private Function Fmt15(ByVal X As Double) As String
'
'==============================================================================
' Fmt15
'------------------------------------------------------------------------------
' PURPOSE
'   Formats X to exactly 15 significant digits in scientific notation with a US
'   decimal point. This is within VBA's reliable precision, so the output is not
'   silently re-rounded.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim S                   As String          'Formatted value
'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    If X = 0# Then
        Fmt15 = "0E+000"
        Exit Function
    End If

    S = Format$(X, "0.00000000000000E+000")    '1 + 14 = 15 significant digits
    Fmt15 = Replace(S, ",", ".")               'Force US decimal regardless of locale
End Function
