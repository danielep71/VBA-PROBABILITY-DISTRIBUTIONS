Attribute VB_Name = "M_STATS_PROBDIST_PROTECTION"
'==============================================================================
' MODULE: M_STATS_PROBDIST_PROTECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Apply the demo workbook's one worksheet protection policy (#600): the
'   contents, drawing objects and scenarios of a sheet are protected, for
'   the user interface only, without a password, and every cell stays
'   selectable. The build saves every sheet protected; this module restores
'   the user-interface-only mode, which Excel does not save with the file,
'   so the workbook's own macros can still change a protected sheet.
'
' PUBLIC SURFACE
'   ProtectDemoSheet: protect one sheet of this workbook with the policy.
'   RestoreDemoProtection: protect again, with the policy, every sheet of
'   this workbook that is protected; called first by Workbook_Open.
'
' DESIGN
'   Protection prevents accidental edits; it is not a security boundary,
'   and formulas stay visible. Only the input ranges of the sheet plans are
'   unlocked (tools/demobuild/*_plan.py). A sheet that is not protected is
'   left as it is: the saved file is the record of what is protected, and a
'   partly built workbook keeps working. The routines work on ThisWorkbook
'   alone, keep no module-level state and keep the workbook's Saved flag.
'
' DEPENDENCIES
'   None.
'==============================================================================

Option Explicit

Public Sub ProtectDemoSheet( _
    ByVal Sheet As Worksheet)
'
'==============================================================================
'                              ProtectDemoSheet
'------------------------------------------------------------------------------
' PURPOSE
'   Protect a sheet of this workbook with the policy of this module.
'
' INPUTS
'   Sheet   A worksheet of ThisWorkbook.
'
' ERROR POLICY
'   Raises when the sheet belongs to another workbook, and passes on any
'   error of Excel's Protect.
'==============================================================================
'
        If Not Sheet.Parent Is ThisWorkbook Then
            Err.Raise vbObjectError + 600, "ProtectDemoSheet", _
                      "The sheet " & Sheet.Name & " is not a sheet of this workbook."
        End If
        Sheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True
        Sheet.EnableSelection = xlNoRestrictions

End Sub

Public Function RestoreDemoProtection() As Long
'
'==============================================================================
'                            RestoreDemoProtection
'------------------------------------------------------------------------------
' PURPOSE
'   Protect again, with the policy, every protected sheet of this workbook,
'   so that its macros may change it in this Excel session. The workbook's
'   Saved flag is kept: opening the workbook does not mark it as changed.
'
' RETURNS
'   The number of sheets protected again.
'
' ERROR POLICY
'   Re-raises the first error after the Saved flag is restored.
'==============================================================================
'
        Dim Sheet               As Worksheet    'Each worksheet
        Dim WasSaved            As Boolean      'The workbook's Saved flag before
        Dim Count               As Long         'Sheets protected again
        Dim ErrorNumber         As Long         'The first error's number
        Dim ErrorDescription    As String       'The first error's description

        WasSaved = ThisWorkbook.Saved
        On Error GoTo Failed
        For Each Sheet In ThisWorkbook.Worksheets
            If Sheet.ProtectContents Then
                ProtectDemoSheet Sheet
                Count = Count + 1
            End If
        Next Sheet
        ThisWorkbook.Saved = WasSaved
        RestoreDemoProtection = Count
        Exit Function

Failed:
        ErrorNumber = Err.Number
        ErrorDescription = Err.Description
        ThisWorkbook.Saved = WasSaved
        Err.Raise ErrorNumber, "RestoreDemoProtection", ErrorDescription

End Function

Public Sub DemoProtectionOpened()
'
'==============================================================================
'                            DemoProtectionOpened
'------------------------------------------------------------------------------
' PURPOSE
'   Called first by Workbook_Open: restore the user-interface-only mode on
'   the protected sheets before the sheets' own open handlers write to
'   them. A failure is shown in the status bar, not in a dialog, so that an
'   unattended opening is not blocked; the sheets stay protected, and the
'   handlers that cannot write report it in their own way.
'
' ERROR POLICY
'   Never raises.
'==============================================================================
'
        On Error GoTo Failed
        RestoreDemoProtection
        Exit Sub

Failed:
        Application.StatusBar = "Probability Distributions: the sheet protection could not be prepared for the macros (" & _
                                Err.Description & ")."

End Sub
