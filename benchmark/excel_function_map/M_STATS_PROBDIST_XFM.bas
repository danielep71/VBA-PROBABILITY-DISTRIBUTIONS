Attribute VB_Name = "M_STATS_PROBDIST_XFM"
Option Explicit

'One Double and its two 32-bit words, for exact transport through text
Private Type XFM_Words
    Low                     As Long
    High                    As Long
End Type

Private Type XFM_Number
    Value                   As Double
End Type

'An argument passed exactly: the prefix, then the 16 hexadecimal digits of
'its Double (#493). Excel's formula parser keeps 15 significant digits, so
'such an argument reaches both formulas through a cell of the first worksheet
Private Const EXACT_PREFIX    As String = "#X"     'Marks an exact argument
Private Const EXACT_COLUMN    As Long = 26         'Column Z holds exact arguments

'==============================================================================
' M_STATS_PROBDIST_XFM
'------------------------------------------------------------------------------
' PURPOSE
'   Export macro for the map from Excel's distribution functions to the
'   library's (#330, benchmark/excel_function_map/README.md). At each row it
'   evaluates Excel's own formula and the library expression that replaces
'   it, and records both results exactly.
'
' USAGE
'   Export_ExcelFunctionMap fills excel_function_map_grid.csv. It finds the
'   file beside the workbook, or asks for it; ci/Export-ExcelGrids.ps1 runs
'   it on the self-hosted runner with the file staged beside the export
'   workbook.
'
' GRID FORMAT (study grid; 7 columns)
'   point_id, kind, excel_formula, kstats_call, reference,
'   observed_excel, observed_kstats
'
'   The macro writes the last two. The two formulas are stored with ";"
'   between arguments; the macro puts the commas back before it evaluates
'   them. It never reads the reference.
'
'   An argument that 15 significant digits do not write exactly is stored
'   as #X and the 16 hexadecimal digits of its Double; the macro writes it
'   to a cell of column Z and passes the cell to both formulas (#493).
'
' EVALUATION
'   Both formulas go through the Evaluate method of a worksheet of this
'   workbook, so each is computed as a cell would compute it and the
'   library's functions resolve to this workbook's own modules.
'
' ERROR POLICY
'   A formula that returns a worksheet error, or a value that is not a
'   number, is recorded as ERROR. A result is recorded as the 16 hexadecimal
'   digits of its Double.
'
' UPDATED
'   2026-12-02
'==============================================================================


Public Sub Export_ExcelFunctionMap()
'
'==============================================================================
' Export_ExcelFunctionMap
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of excel_function_map_grid.csv.
'==============================================================================
'
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

    Filled = ExportFile("excel_function_map_grid.csv", "Excel function map", Path)
    If Filled < 0 Then Exit Sub

    MsgBox "Excel function map complete: " & Filled & _
           " observation(s) written to" & vbCrLf & Path, _
           vbInformation, "Excel function map"
End Sub

Public Sub Export_ExcelFloor()

'
'------------------------------------------------------------------------------
'                         EXPORT THE EXCEL FLOOR GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of excel_floor_grid.csv
'
' WHY THIS EXISTS
'   The release rule is that the library is nowhere less accurate than Excel
'   (#493). The floor grid holds, for every comparable point of the certified
'   grids, the library call and each Excel formulation of the same quantity;
'   this macro evaluates both sides as cells would, like the function map
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates excel_floor_grid.csv beside the workbook, or asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xfl_floor; benchmark/excel_function_map/floor_check.py judges the result
'
' UPDATED
'   2026-11-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("excel_floor_grid.csv", "Excel floor", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Excel floor complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Excel floor"

End Sub

Public Sub Export_PrefactorHoldout()

'
'------------------------------------------------------------------------------
'                      EXPORT THE PREFACTOR HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of prefactor_holdout_grid.csv
'
' WHY THIS EXISTS
'   The incomplete-beta prefactor rule (#175) is judged on points no source
'   has evaluated in Excel, and against Excel's own functions at the same
'   points. The grid has the format of the Excel floor grid, so the same
'   evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates prefactor_holdout_grid.csv beside the workbook, or asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xfp_prefactor; benchmark/beta_prefactor_study/prefactor_study.py judges
'   the result
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("prefactor_holdout_grid.csv", "Prefactor holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Prefactor holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Prefactor holdout"

End Sub

Public Sub Export_PrefactorHoldout2()

'
'------------------------------------------------------------------------------
'                   EXPORT THE SECOND PREFACTOR HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of prefactor_holdout2_grid.csv
'
' WHY THIS EXISTS
'   The first candidate of the incomplete-beta prefactor rule (#175) was
'   rejected on the first holdout, which is revealed since. The second
'   registration is judged on points of its own, again against Excel's
'   functions at the same points
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates prefactor_holdout2_grid.csv beside the workbook, or asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xfp_prefactor2; benchmark/beta_prefactor_study/prefactor_study2.py judges
'   the result
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("prefactor_holdout2_grid.csv", "Prefactor holdout 2", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Prefactor holdout 2 complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Prefactor holdout 2"

End Sub

Public Sub Export_DeviancePairHoldout()

'
'------------------------------------------------------------------------------
'                    EXPORT THE DEVIANCE PAIR HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of deviance_pair_holdout_grid.csv
'
' WHY THIS EXISTS
'   The rule that carries the Loader deviance as a pair of Doubles (#498) is
'   judged on points no source has evaluated in Excel, and against Excel's
'   own functions at the same points. The grid has the format of the Excel
'   floor grid, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates deviance_pair_holdout_grid.csv beside the workbook, or asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xdp_pair; benchmark/deviance_pair_study/pair_study.py judges
'   the result
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("deviance_pair_holdout_grid.csv", _
            "Deviance pair holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Deviance pair holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Deviance pair holdout"

End Sub

Public Sub Export_DensityPairHoldout()

'
'------------------------------------------------------------------------------
'                    EXPORT THE DENSITY PAIR HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of density_pair_holdout_grid.csv
'
' WHY THIS EXISTS
'   The rule that carries the Beta, F and Student t densities as pairs of
'   Doubles (#501) is judged on points no source has evaluated in Excel, and
'   against Excel's own functions at the same points. The grid has the format
'   of the Excel floor grid, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates density_pair_holdout_grid.csv beside the workbook, or asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xdn_pair; benchmark/density_pair_study/density_study.py judges
'   the result
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("density_pair_holdout_grid.csv", _
            "Density pair holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Density pair holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Density pair holdout"

End Sub

Public Sub Export_HypergeometricPairHoldout()

'
'------------------------------------------------------------------------------
'                 EXPORT THE HYPERGEOMETRIC PAIR HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of hypergeometric_pair_holdout_grid.csv
'
' WHY THIS EXISTS
'   The rule that carries the Hypergeometric mass function as pairs of
'   Doubles (#496) is judged on points no source has evaluated in Excel, and
'   against Excel's own functions at the same points. The grid has the format
'   of the Excel floor grid, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates hypergeometric_pair_holdout_grid.csv beside the workbook, or
'     asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xhg_pair; benchmark/hypergeometric_pair_study/hyper_study.py judges
'   the result
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("hypergeometric_pair_holdout_grid.csv", _
            "Hypergeometric pair holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Hypergeometric pair holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Hypergeometric pair holdout"

End Sub

Public Sub Export_NegativeBinomialPairHoldout()

'
'------------------------------------------------------------------------------
'                EXPORT THE NEGATIVE BINOMIAL PAIR HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of
'   negative_binomial_pair_holdout_grid.csv
'
' WHY THIS EXISTS
'   The rule that carries the Negative Binomial and Geometric mass functions
'   as pairs of Doubles (#504) is judged on points no source has evaluated in Excel, and
'   against Excel's own functions at the same points. The grid has the format
'   of the Excel floor grid, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates negative_binomial_pair_holdout_grid.csv beside the workbook,
'     or asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xnb_pair; benchmark/negative_binomial_pair_study/nb_study.py judges
'   the result
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("negative_binomial_pair_holdout_grid.csv", _
            "Negative Binomial pair holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Negative Binomial pair holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Negative Binomial pair holdout"

End Sub

Public Sub Export_StudentTFarTailHoldout()

'
'------------------------------------------------------------------------------
'                 EXPORT THE STUDENT T FAR-TAIL HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of
'   student_t_far_tail_holdout_grid.csv
'
' WHY THIS EXISTS
'   The rule that carries the Student t tail beyond |t| = 16 as pairs of
'   Doubles (#365) is judged on points no source has evaluated in Excel, and
'   against Excel's own functions at the same points. The grid has the format
'   of the Excel floor grid, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates student_t_far_tail_holdout_grid.csv beside the workbook, or
'     asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xtt_tail; benchmark/student_t_far_tail_study/tt_study.py judges the
'   result
'
' UPDATED
'   2026-11-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("student_t_far_tail_holdout_grid.csv", _
            "Student t far-tail holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Student t far-tail holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Student t far-tail holdout"

End Sub

Public Sub Export_BetaLargeShapeHoldout()

'
'------------------------------------------------------------------------------
'                   EXPORT THE BETA LARGE-SHAPE HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of
'   beta_large_shape_holdout_grid.csv
'
' WHY THIS EXISTS
'   The rule that carries the incomplete beta at large shapes as pairs of
'   Doubles (#495) is judged on points no source has evaluated in Excel, and
'   against Excel's own functions at the same points. The grid has the format
'   of the Excel floor grid, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_large_shape_holdout_grid.csv beside the workbook, or
'     asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xls_shape; benchmark/beta_large_shape_pair_study/ls_study.py judges the
'   result
'
' UPDATED
'   2026-11-30
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("beta_large_shape_holdout_grid.csv", _
            "Beta large-shape holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta large-shape holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta large-shape holdout"

End Sub

Public Sub Export_PairGateHoldout()

'
'------------------------------------------------------------------------------
'                      EXPORT THE PAIR GATE HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of
'   pair_gate_holdout_grid.csv
'
' WHY THIS EXISTS
'   The rule that takes the pair routes only where the route in one Double
'   is not accurate enough (#513) is judged on points no source has evaluated
'   in Excel, and against Excel's own functions at the same points. The grid
'   has the format of the Excel floor grid, so the same evaluator fills both
'   sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates pair_gate_holdout_grid.csv beside the workbook, or
'     asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xpg_gate; benchmark/pair_gate_study/gate_study.py judges the result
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
    'Evaluate every formula of the grid
        Filled = ExportFile("pair_gate_holdout_grid.csv", _
            "Pair gate holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Pair gate holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Pair gate holdout"

End Sub

Public Sub Export_BetaFractionHoldout()

'
'------------------------------------------------------------------------------
'                      EXPORT THE BETA FRACTION HOLDOUT GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of
'   beta_fraction_holdout_grid.csv
'
' WHY THIS EXISTS
'   The new fraction and factor of the incomplete beta (#626) are judged on
'   points no threshold was chosen on, and against Excel's own functions at
'   the same points. The grid has the format of the Excel floor grid, so the
'   same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_fraction_holdout_grid.csv beside the workbook, or
'     asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xbf_holdout; benchmark/beta_fraction_study/bf_study.py judges the result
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
    'Evaluate every formula of the grid
        Filled = ExportFile("beta_fraction_holdout_grid.csv", _
            "Beta fraction holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta fraction holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta fraction holdout"

End Sub

Public Sub Export_BetaInverseTinyShapeHoldout()

'
'------------------------------------------------------------------------------
'                 EXPORT THE BETA INVERSE SMALL-SHAPE HOLDOUT
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of
'   beta_inverse_tiny_shape_holdout_grid.csv
'
' WHY THIS EXISTS
'   The study of the Beta inverse at small shapes (#518) found, in Python, a
'   tail taken as a complement that no committed grid holds; this grid asks
'   Excel for the library and BETA.INV at the study's 160 holdout points. It
'   has the format of the Excel floor grid, its arguments passed exactly
'   through cells, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_inverse_tiny_shape_holdout_grid.csv beside the workbook, or
'     asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xbi_tiny; benchmark/beta_inverse_tiny_shape_study/evaluate_excel.py
'   judges the result
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("beta_inverse_tiny_shape_holdout_grid.csv", _
            "Beta inverse small-shape holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta inverse small-shape holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta inverse small-shape holdout"

End Sub

Public Sub Export_BetaInverseSmallShapeFix()

'
'------------------------------------------------------------------------------
'               EXPORT THE BETA INVERSE SMALL-SHAPE FIX HOLDOUT
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of
'   beta_inverse_small_shape_fix_grid.csv
'
' WHY THIS EXISTS
'   The rule registered for the Beta inverse at small shapes (#518) is judged
'   on a fresh holdout, against BETA.INV at the same points; this grid asks
'   Excel for both at its 200 points. It
'   has the format of the Excel floor grid, its arguments passed exactly
'   through cells, so the same evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_inverse_small_shape_fix_grid.csv beside the workbook, or
'     asks for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xbi_fix; benchmark/beta_inverse_small_shape_fix/judge.py judges the
'   result
'
' UPDATED
'   2026-12-04
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Path                As String          'File written
    Dim Filled              As Long            'Rows written, or -1

'------------------------------------------------------------------------------
' EXPORT THE GRID
'------------------------------------------------------------------------------
    'Evaluate every formula of the grid
        Filled = ExportFile("beta_inverse_small_shape_fix_grid.csv", _
            "Beta inverse small-shape fix holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta inverse small-shape fix holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta inverse small-shape fix holdout"

End Sub

Public Sub Export_BetaInversePairPolish()

'
'------------------------------------------------------------------------------
'                 EXPORT THE BETA INVERSE PAIR POLISH HOLDOUT
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of beta_inverse_pair_polish_grid.csv
'
' WHY THIS EXISTS
'   The second rule registered for the Beta inverse at small shapes (#518) is
'   judged on a fresh holdout, against BETA.INV at the same points; this grid
'   asks Excel for both at its 200 points. It has the format of the Excel
'   floor grid, its arguments passed exactly through cells, so the same
'   evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_inverse_pair_polish_grid.csv beside the workbook, or asks
'     for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xbi_pol; benchmark/beta_inverse_pair_polish/judge.py judges the result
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
    'Evaluate every formula of the grid
        Filled = ExportFile("beta_inverse_pair_polish_grid.csv", _
            "Beta inverse pair polish holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta inverse pair polish holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta inverse pair polish holdout"

End Sub

Public Sub Export_BetaInverseOneStepPolish()

'
'------------------------------------------------------------------------------
'               EXPORT THE BETA INVERSE ONE-STEP POLISH HOLDOUT
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the two observation columns of beta_inverse_one_step_polish_grid.csv
'
' WHY THIS EXISTS
'   The third rule registered for the Beta inverse at small shapes (#518) is
'   judged on a fresh holdout, against BETA.INV at the same points; this grid
'   asks Excel for both at its 200 points. It has the format of the Excel
'   floor grid, its arguments passed exactly through cells, so the same
'   evaluator fills both sides
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Locates beta_inverse_one_step_polish_grid.csv beside the workbook, or asks
'     for it
'   - Evaluates every formula of the grid through ExportFile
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
'   xbi_one; benchmark/beta_inverse_one_step_polish/judge.py judges the result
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
    'Evaluate every formula of the grid
        Filled = ExportFile("beta_inverse_one_step_polish_grid.csv", _
            "Beta inverse one-step polish holdout", Path)
    'Stop when the export failed or was cancelled
        If Filled < 0 Then Exit Sub

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Report the rows written
        MsgBox "Beta inverse one-step polish holdout complete: " & Filled & _
            " observation(s) written to" & vbCrLf & Path, _
            vbInformation, "Beta inverse one-step polish holdout"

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
'   Fills the observation columns of the grid file, row by row. Returns the
'   number of rows written, or -1 when the file was not chosen or the export
'   failed; the failure is reported here, the success by the caller.
'
' BEHAVIOR
'   - Reads the whole file, evaluates every data row, rewrites the file.
'   - A row with fewer than 7 fields is left as it is and not counted.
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
    Dim Filled              As Long            'Rows written
    Dim I                   As Long            'Row index
'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    On Error GoTo Err_Handler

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
            If UBound(Cols) < 6 Then GoTo ContinueRow

            Cols(5) = Observed(CStr(Cols(2)))
            Cols(6) = Observed(CStr(Cols(3)))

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

Private Function Observed(ByVal Stored As String) As String

'
'------------------------------------------------------------------------------
'                         EVALUATE ONE STORED FORMULA
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates one stored formula as a cell of this workbook would and
'   returns the bits of its result, or ERROR
'
' BEHAVIOR
'   - Puts the commas back and passes each exact argument through a cell
'     (Resolved)
'   - Evaluates the formula on the first worksheet
'
' ERROR POLICY
'   A worksheet error, a value that is not a number, or a failure of
'   Resolved is recorded as ERROR
'
' UPDATED
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim V                   As Variant         'Result of the formula

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record any failure of the evaluation as ERROR
        On Error GoTo Failed

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Evaluate the formula with its commas restored and its exact arguments in cells
        V = ThisWorkbook.Worksheets(1).Evaluate(Resolved(Replace(Trim$(Stored), ";", ",")))
    'Record a number by its bits and anything else as ERROR
        If IsError(V) Then
            Observed = "ERROR"
        ElseIf VarType(V) = vbDouble Or VarType(V) = vbInteger Or VarType(V) = vbLong Then
            Observed = ToBits(CDbl(V))
        Else
            Observed = "ERROR"
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Record the failure as ERROR
        Observed = "ERROR"

End Function

Private Function Resolved(ByVal Formula As String) As String

'
'------------------------------------------------------------------------------
'                      PASS EXACT ARGUMENTS THROUGH CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Replaces each exact argument of the formula (EXACT_PREFIX and 16
'   hexadecimal digits) with the address of a cell that holds its Double
'
' WHY THIS EXISTS
'   Excel's formula parser keeps 15 significant digits, so a longer literal
'   would change the argument; a cell holds every Double exactly (#493)
'
' INPUTS
'   Formula
'     A formula with its commas in place
'
' RETURNS
'   The formula with each exact argument replaced by $Z$1, $Z$2, ... in
'   order; a formula without one is returned as it is
'
' BEHAVIOR
'   - Finds each exact argument from the left
'   - Writes its Double to the next cell of column Z of the first worksheet
'     and reads the cell back
'   - Replaces the argument with the cell's address
'
' ERROR POLICY
'   Raises when the digits are not 16 hexadecimal digits, or when the cell
'   does not read back the same bits; Observed records ERROR then
'
' DEPENDENCIES
'   FromBits, ToBits; the first worksheet of this workbook
'
' NOTES
'   The cells keep their last values; nothing else reads column Z
'
' UPDATED
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Position            As Long            'Start of the next exact argument
    Dim Bits                As String          'Its hexadecimal digits
    Dim Slot                As Long            'Row of the cell that holds it
    Dim Holder              As Range           'That cell

'------------------------------------------------------------------------------
' REPLACE EXACT ARGUMENTS
'------------------------------------------------------------------------------
    'Find the first exact argument
        Position = InStr(1, Formula, EXACT_PREFIX, vbBinaryCompare)
    'Put each one in the next cell of column Z and check it reads back exactly
        Do While Position > 0
            Bits = Mid$(Formula, Position + Len(EXACT_PREFIX), 16)
            If Not Bits Like String$(16, "?") Or Bits Like "*[!0-9A-F]*" Then
                Err.Raise vbObjectError + 513, "Resolved", "Not an exact argument: " & Bits
            End If
            Slot = Slot + 1
            Set Holder = ThisWorkbook.Worksheets(1).Cells(Slot, EXACT_COLUMN)
            Holder.Value2 = FromBits(Bits)
            If ToBits(CDbl(Holder.Value2)) <> Bits Then
                Err.Raise vbObjectError + 514, "Resolved", "The cell does not hold " & Bits
            End If
            Formula = Left$(Formula, Position - 1) & Holder.Address & _
                Mid$(Formula, Position + Len(EXACT_PREFIX) + 16)
            Position = InStr(1, Formula, EXACT_PREFIX, vbBinaryCompare)
        Loop

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the formula and release the cell
        Resolved = Formula
        Set Holder = Nothing

End Function

Private Function FromBits(ByVal Bits As String) As Double

'
'------------------------------------------------------------------------------
'                         READ A DOUBLE FROM ITS BITS
'------------------------------------------------------------------------------
' PURPOSE
'   The Double whose 64 bits are the 16 hexadecimal digits Bits, most
'   significant first; the inverse of ToBits
'
' UPDATED
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Words               As XFM_Words       'The two halves
    Dim Number              As XFM_Number      'The same eight bytes as a Double

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Read the two 32-bit words
        Words.High = CLng("&H" & Left$(Bits, 8))
        Words.Low = CLng("&H" & Right$(Bits, 8))
    'Reinterpret the eight bytes as a Double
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
    Dim Words               As XFM_Words       'The two halves
    Dim Number              As XFM_Number      'The same eight bytes as a Double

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
