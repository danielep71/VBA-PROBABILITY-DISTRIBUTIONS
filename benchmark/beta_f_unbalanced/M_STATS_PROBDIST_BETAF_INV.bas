Attribute VB_Name = "M_STATS_PROBDIST_BETAF_INV"

Option Explicit

'==============================================================================
' M_STATS_PROBDIST_BETAF_INV
'------------------------------------------------------------------------------
' PURPOSE
'   Self-contained export macro for the unbalanced Beta/F INVERSE study. Fills
'   the observed_vba column of beta_f_inverse_grid.csv with the quantile returned
'   by the public inverse functions. The analysis computes both the quantile
'   error and the forward-probability residual (quantile pushed back through the
'   true CDF), since inverse solvers amplify normalization error differently.
'
' USAGE
'   Run Export_BetaF_Inverse and pick beta_f_inverse_grid.csv in the dialog.
'
' GRID FORMAT (header row, then one row per evaluation)
'   function, vba_kernel, arg1, arg2, arg3, reference, observed_vba
'
'   arg1 is the target probability p; arg2 and arg3 are the shape / df
'   parameters. This macro writes observed_vba (column index 6) and never reads
'   the reference column, so the observed side stays independent.
'
' ERROR POLICY
'   The K_STATS_ inverse functions return Variant and may return CVErr. A CVErr,
'   a non-numeric result or a runtime fault is written as the token ERROR, which
'   the analysis treats as an unusable point rather than a pass.
'
' DEPENDENCIES
'   - K_STATS_Beta_InverseCumulative
'   - K_STATS_F_InverseCumulative
'
' UPDATED
'   2026-07-23
'==============================================================================


Public Sub Export_BetaF_Inverse()
'
'==============================================================================
' Export_BetaF_Inverse
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the observed_vba column of the inverse grid in place with the returned
'   quantile x.
'
' BEHAVIOR
'   Reads the whole file and normalizes line endings before splitting, so
'   LF-only, CR-only and CRLF grids all parse. VBA Line Input is CR-delimited
'   and would swallow an entire LF-only file (.gitattributes stores *.csv as
'   eol=lf) as a single line, silently writing nothing.
'
' ERROR POLICY
'   Any failure closes the handles and reports once; the grid is left as found.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'Resolved grid path
    Dim Lines()             As String          'File lines
    Dim Raw                 As String          'File contents
    Dim FileNum             As Integer         'Input file handle
    Dim OutNum              As Integer         'Output file handle
    Dim Cols                As Variant         'Split fields of one row
    Dim Sep                 As String          'Field separator
    Dim P                   As Double          'Target probability (arg1)
    Dim A2                  As Double          'Shape / df parameter 1
    Dim A3                  As Double          'Shape / df parameter 2
    Dim Filled              As Long            'Rows written
    Dim I                   As Long            'Row index
'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    On Error GoTo Err_Handler
    'Resolve the grid path (robust to OneDrive / SharePoint, where
    'ThisWorkbook.Path returns an http URL that Open cannot use)
        Path = ResolveGridPath()
        If Len(Path) = 0 Then Exit Sub          'User cancelled the picker
        Filled = 0
        Sep = ","
    'Read the whole file
        FileNum = FreeFile
        Open Path For Input As #FileNum
        Raw = Input$(LOF(FileNum), FileNum)
        Close #FileNum
    'Normalize line endings and split
        Raw = Replace(Raw, vbCrLf, vbLf)
        Raw = Replace(Raw, vbCr, vbLf)
        Lines = Split(Raw, vbLf)
'------------------------------------------------------------------------------
' EVALUATE EACH ROW
'------------------------------------------------------------------------------
    'Row 0 is the header; data starts at row 1
        For I = 1 To UBound(Lines)
            If Len(Trim$(Lines(I))) = 0 Then GoTo ContinueRow

            Cols = Split(Lines(I), Sep)
            If UBound(Cols) < 6 Then GoTo ContinueRow

            P = ParseDouble(Cols(2))
            A2 = ParseDouble(Cols(3))
            A3 = ParseDouble(Cols(4))

            Cols(6) = EvaluateInverse(Trim$(Cols(0)), P, A2, A3)
            Lines(I) = Join(Cols, Sep)
            Filled = Filled + 1
ContinueRow:
        Next I
'------------------------------------------------------------------------------
' WRITE BACK
'------------------------------------------------------------------------------
        OutNum = FreeFile
        Open Path For Output As #OutNum
        For I = 0 To UBound(Lines)
            If I < UBound(Lines) Or Len(Lines(I)) > 0 Then Print #OutNum, Lines(I)
        Next I
        Close #OutNum

    MsgBox "Beta/F inverse study complete: " & Filled & _
           " observation(s) written to" & vbCrLf & Path, _
           vbInformation, "Beta/F inverse study"
    Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    On Error Resume Next
    Close #FileNum
    Close #OutNum
    MsgBox "Beta/F inverse study failed: " & Err.Description, vbExclamation, _
           "Beta/F inverse study"
End Sub

Private Function EvaluateInverse( _
    ByVal FuncName As String, _
    ByVal P As Double, _
    ByVal A2 As Double, _
    ByVal A3 As Double) _
    As String
'
'==============================================================================
' EvaluateInverse
'------------------------------------------------------------------------------
' PURPOSE
'   Dispatches the public inverse functions and returns a string token: a
'   full-precision quantile on success, or ERROR on any worksheet error.
'
' INPUTS
'   FuncName    contract function name from the grid
'   P           target probability
'   A2, A3      shape / df parameters
'
' RETURNS
'   Full-precision hi;lo token, or the literal ERROR.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim V                   As Variant         'Raw function result
'------------------------------------------------------------------------------
' DISPATCH
'------------------------------------------------------------------------------
    On Error GoTo Err_Handler

    Select Case FuncName
        Case "Beta_InverseCumulative":  V = K_STATS_Beta_InverseCumulative(P, A2, A3)
        Case "F_InverseCumulative":     V = K_STATS_F_InverseCumulative(P, A2, A3)

        Case Else
            EvaluateInverse = "ERROR"
            Exit Function
    End Select
'------------------------------------------------------------------------------
' RETURN SUCCESS
'------------------------------------------------------------------------------
    If IsError(V) Then
        EvaluateInverse = "ERROR"
    ElseIf Not IsNumeric(V) Then
        EvaluateInverse = "ERROR"
    Else
        EvaluateInverse = FormatFullPrecision(CDbl(V))
    End If
    Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Err_Handler:
    EvaluateInverse = "ERROR"
End Function

Private Function ResolveGridPath() As String
'
'==============================================================================
' ResolveGridPath
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a usable LOCAL path to beta_f_inverse_grid.csv, or an empty string
'   if the user cancels.
'
' WHY THIS EXISTS
'   ThisWorkbook.Path returns an http(s) URL when the workbook lives on OneDrive
'   or SharePoint, and Open cannot use it. Falling back to the file picker keeps
'   the macro usable there.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim BookPath            As String          'Workbook folder
    Dim Candidate           As String          'Path next to the workbook
    Dim Picked              As Variant         'File-dialog result
'------------------------------------------------------------------------------
' RESOLVE
'------------------------------------------------------------------------------
    BookPath = ThisWorkbook.Path
    If Len(BookPath) > 0 And LCase$(Left$(BookPath, 4)) <> "http" Then
        Candidate = BookPath & Application.PathSeparator & "beta_f_inverse_grid.csv"
        If Len(Dir$(Candidate)) > 0 Then
            ResolveGridPath = Candidate
            Exit Function
        End If
    End If

    MsgBox "Could not locate beta_f_inverse_grid.csv automatically " & _
           "(the workbook may be on OneDrive/SharePoint). Please select it.", _
           vbInformation, "Locate inverse grid"
    Picked = Application.GetOpenFilename( _
        FileFilter:="Inverse grid (*.csv),*.csv", _
        Title:="Select beta_f_inverse_grid.csv")

    If VarType(Picked) = vbBoolean Then
        ResolveGridPath = vbNullString
    Else
        ResolveGridPath = CStr(Picked)
    End If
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
'   Renders a Double as a two-part sum "hi;lo", so hi + lo summed in Double
'   precision on the Python side reproduces the original Double exactly.
'
' WHY TWO PARTS
'   Format$, Str$ and CDec all cap a Double at about 15 significant digits,
'   which is coarser than the accuracy this study measures. Writing the residual
'   X - hi as a second field carries the low-order bits hi dropped.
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
'   Formats X to 15 significant digits in scientific notation with a US decimal
'   point, whatever the local settings are.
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
