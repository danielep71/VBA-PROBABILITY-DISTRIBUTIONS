Attribute VB_Name = "M_STATS_PROBDIST_BTH"
Option Explicit

'One Double and its two 32-bit words, for exact transport through text
Private Type BTH_Words
    Low                     As Long
    High                    As Long
End Type

Private Type BTH_Number
    Value                   As Double
End Type

Private Const BTH_FILE      As String = "beta_inverse_tiny_tail_holdout_grid.csv"
Private Const BTH_TITLE     As String = "Beta inverse tiny-tail holdout"
Private Const BTH_FIELDS    As Long = 18       'Columns of a data row

'==============================================================================
' M_STATS_PROBDIST_BTH
'------------------------------------------------------------------------------
' PURPOSE
'   Export macro for the #361 holdout of the correction of the regime the
'   pair reconstruction of #35 leaves to the old routine
'   (benchmark/beta_inverse_tiny_tail_correction/PREREGISTRATION.md). At each
'   row it calls the beta inverse pair routine and the public inverse the row
'   names, and records both members of the pair and the public result as the
'   16 hexadecimal digits of their Doubles.
'
' USAGE
'   Export_BetaInverseTinyTailHoldout fills beta_inverse_tiny_tail_holdout_grid.csv. It finds
'   the file beside the workbook, or asks for it; ci/Export-ExcelGrids.ps1
'   runs it on the self-hosted runner as the study export bth_holdout (#225).
'
' GRID FORMAT (study grid; 18 columns)
'   point_id, kind, func, path, p_bits, a_bits, b_bits,
'   pp_bits, pq_bits, pa_bits, pb_bits, ref_x, ref_y, ref_public,
'   pair_status, x_bits, y_bits, public
'
'   The macro writes the last four columns. The arguments are rebuilt from
'   their bit patterns, so no decimal text is parsed. It never reads the
'   references, so the observed side stays independent.
'
'       pair    PROB_TryBetaInvRegularized(PP, PQ, PA, PB, X, Y, FailMsg)
'       func F      K_STATS_F_InverseCumulative(P, A, B)
'       func Beta   K_STATS_Beta_InverseCumulative(P, A, B)
'
' ERROR POLICY
'   pair_status is OK, or FAIL and the failure message with its commas
'   removed, or ERROR, the error number and its description for a runtime
'   fault (commas and line breaks removed); x_bits and y_bits are empty unless
'   it is OK. A public function that returns a worksheet error is recorded as
'   CVERR and a runtime fault as ERROR. Neither is ever scored as a value.
'
' DEPENDENCIES
'   - PROB_TryBetaInvRegularized                (M_STATS_PROBDIST_SPECIALFUNCS)
'   - K_STATS_F_InverseCumulative               (M_STATS_PROBDIST_TFAMILY)
'   - K_STATS_Beta_InverseCumulative            (M_STATS_PROBDIST_CONTINUOUS)
'
' UPDATED
'   2026-12-10
'==============================================================================


Public Sub Export_BetaInverseTinyTailHoldout()
'
'==============================================================================
' Export_BetaInverseTinyTailHoldout
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the observation columns of beta_inverse_tiny_tail_holdout_grid.csv.
'==============================================================================
'
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

    Filled = ExportFile(BTH_FILE, BTH_TITLE, Path)
    If Filled < 0 Then Exit Sub

    MsgBox "Beta inverse tiny-tail holdout complete: " & Filled & _
           " observation(s) written to" & vbCrLf & Path, _
           vbInformation, BTH_TITLE
End Sub

Private Function ExportFile( _
    ByVal FileName As String, _
    ByVal Title As String, _
    ByRef Path As String) _
    As Long
'
'==============================================================================
' ExportFile
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the value column of one grid file, row by row. Returns the number
'   of rows written, or -1 when the file was not chosen or the export
'   failed; the failure is reported here, the success by the caller.
'
' BEHAVIOR
'   - Reads the whole file, evaluates every data row, rewrites the file.
'   - A row with fewer than 18 fields, or with an argument that is not 16
'     hexadecimal digits, is left as it is and not counted.
'==============================================================================
'
'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Lines()             As String          'File lines
    Dim Raw                 As String          'File contents
    Dim FileNum             As Integer         'Input file handle
    Dim OutNum              As Integer         'Output file handle
    Dim Cols                As Variant         'Split fields of one row
    Dim P                   As Double          'Probability of the public call
    Dim A                   As Double          'Its first parameter
    Dim B                   As Double          'Its second parameter
    Dim K                   As Long            'Argument column index
    Dim Filled              As Long            'Rows written
    Dim I                   As Long            'Row index
'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    On Error GoTo Err_Handler

    'Resolve the grid path (robust to OneDrive / SharePoint, where
    'ThisWorkbook.Path returns an http URL that Open cannot use)
        Path = ResolveGridPath(FileName, Title)
        ExportFile = -1
        If Len(Path) = 0 Then Exit Function     'User cancelled the picker

        Filled = 0

        FileNum = FreeFile
        Open Path For Input As #FileNum
        Raw = Input$(LOF(FileNum), FileNum)
        Close #FileNum

        Raw = Replace(Raw, vbCrLf, vbLf)
        Raw = Replace(Raw, vbCr, vbLf)
        Lines = Split(Raw, vbLf)
'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Row 0 is the header; data starts at row 1
        For I = 1 To UBound(Lines)
            If Len(Trim$(Lines(I))) = 0 Then GoTo ContinueRow

            Cols = Split(Lines(I), ",")
            If UBound(Cols) < BTH_FIELDS - 1 Then GoTo ContinueRow
            For K = 4 To 10
                If Not IsBits(CStr(Cols(K))) Then GoTo ContinueRow
            Next K

            P = FromBits(CStr(Cols(4)))
            A = FromBits(CStr(Cols(5)))
            B = FromBits(CStr(Cols(6)))

            ObservePair FromBits(CStr(Cols(7))), FromBits(CStr(Cols(8))), _
                        FromBits(CStr(Cols(9))), FromBits(CStr(Cols(10))), Cols
            Cols(17) = Quantile(CStr(Cols(2)), P, A, B)

            Lines(I) = Join(Cols, ",")
            Filled = Filled + 1
ContinueRow:
        Next I
'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
        OutNum = FreeFile
        Open Path For Output As #OutNum
        For I = 0 To UBound(Lines)
            If I < UBound(Lines) Or Len(Lines(I)) > 0 Then Print #OutNum, Lines(I)
        Next I
        Close #OutNum

    ExportFile = Filled
    Exit Function

Err_Handler:
    On Error Resume Next
    Close #FileNum
    Close #OutNum
    MsgBox Title & " failed: " & Err.Description, _
           vbExclamation, Title
    ExportFile = -1
End Function

Private Sub ObservePair( _
    ByVal PP As Double, _
    ByVal PQ As Double, _
    ByVal PA As Double, _
    ByVal PB As Double, _
    ByRef Cols As Variant)
'
'==============================================================================
' ObservePair
'------------------------------------------------------------------------------
' PURPOSE
'   Calls the beta inverse pair routine and writes pair_status, x_bits and
'   y_bits (columns 14 to 16) of one row.
'==============================================================================
'
    Dim X                   As Double          'Quantile member
    Dim Y                   As Double          'Its complement member
    Dim FailMsg             As String          'Failure message of the routine

    On Error GoTo Err_Handler

    Cols(15) = vbNullString
    Cols(16) = vbNullString
    If PROB_TryBetaInvRegularized(PP, PQ, PA, PB, X, Y, FailMsg) Then
        Cols(14) = "OK"
        Cols(15) = ToBits(X)
        Cols(16) = ToBits(Y)
    Else
        FailMsg = Replace(Replace(FailMsg, vbCr, " "), vbLf, " ")
        Cols(14) = "FAIL " & Trim$(Replace(FailMsg, ",", " "))
    End If
    Exit Sub

Err_Handler:
    Cols(14) = "ERROR " & Err.Number & " " & _
               Trim$(Replace(Replace(Replace(Err.Description, ",", " "), vbCr, " "), vbLf, " "))
    Cols(15) = vbNullString
    Cols(16) = vbNullString
End Sub

Private Function Quantile( _
    ByVal Func As String, _
    ByVal P As Double, _
    ByVal A As Double, _
    ByVal B As Double) _
    As String
    Dim Result              As Variant         'Public function result

    On Error GoTo Err_Handler

    Select Case Func
        Case "F"
            Result = K_STATS_F_InverseCumulative(P, A, B)
        Case "Beta"
            Result = K_STATS_Beta_InverseCumulative(P, A, B)
        Case Else
            Quantile = "ERROR"
            Exit Function
    End Select

    If IsError(Result) Then
        Quantile = "CVERR"
    Else
        Quantile = ToBits(CDbl(Result))
    End If
    Exit Function

Err_Handler:
    Quantile = "ERROR"
End Function

Private Function IsBits(ByVal Text As String) As Boolean
'
'==============================================================================
' IsBits
'------------------------------------------------------------------------------
' PURPOSE
'   True when Text is exactly 16 hexadecimal digits.
'==============================================================================
'
    Dim I                   As Long            'Character index

    If Len(Text) <> 16 Then Exit Function
    For I = 1 To 16
        If InStr(1, "0123456789ABCDEFabcdef", Mid$(Text, I, 1), vbBinaryCompare) = 0 Then
            Exit Function
        End If
    Next I
    IsBits = True
End Function

Private Function FromBits(ByVal Text As String) As Double
'
'==============================================================================
' FromBits
'------------------------------------------------------------------------------
' PURPOSE
'   The Double whose 64 bits are the 16 hexadecimal digits of Text, most
'   significant first.
'==============================================================================
'
    Dim Words               As BTH_Words       'The two halves
    Dim Number              As BTH_Number      'The same eight bytes as a Double

    Words.High = CLng("&H" & Left$(Text, 8))
    Words.Low = CLng("&H" & Mid$(Text, 9, 8))
    LSet Number = Words
    FromBits = Number.Value
End Function

Private Function ToBits(ByVal X As Double) As String
'
'==============================================================================
' ToBits
'------------------------------------------------------------------------------
' PURPOSE
'   The 64 bits of X as 16 hexadecimal digits, most significant first.
'==============================================================================
'
    Dim Words               As BTH_Words       'The two halves
    Dim Number              As BTH_Number      'The same eight bytes as a Double

    Number.Value = X
    LSet Words = Number
    ToBits = Right$("00000000" & Hex$(Words.High), 8) & _
             Right$("00000000" & Hex$(Words.Low), 8)
End Function

Private Function ResolveGridPath( _
    ByVal FileName As String, _
    ByVal Title As String) _
    As String
'
'==============================================================================
' ResolveGridPath
'------------------------------------------------------------------------------
' PURPOSE
'   Finds the grid file beside the workbook, or asks for it.
'==============================================================================
'
    Dim BookPath            As String          'Workbook folder
    Dim Candidate           As String          'Path next to the workbook
    Dim Picked              As Variant         'File-dialog result

    BookPath = ThisWorkbook.Path

    If Len(BookPath) > 0 And LCase$(Left$(BookPath, 4)) <> "http" Then
        Candidate = BookPath & Application.PathSeparator & FileName
        If Len(Dir$(Candidate)) > 0 Then
            ResolveGridPath = Candidate
            Exit Function
        End If
    End If

    MsgBox "Could not locate " & FileName & " automatically " & _
           "(the workbook may be on OneDrive/SharePoint). Please select it.", _
           vbInformation, "Locate " & Title

    Picked = Application.GetOpenFilename( _
        FileFilter:=Title & " (*.csv),*.csv", _
        Title:="Select " & FileName)

    If VarType(Picked) = vbBoolean Then
        ResolveGridPath = vbNullString
    Else
        ResolveGridPath = CStr(Picked)
    End If
End Function
