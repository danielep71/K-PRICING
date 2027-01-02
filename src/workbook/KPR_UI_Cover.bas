Attribute VB_Name = "KPR_UI_Cover"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: KPR_UI_Cover
'------------------------------------------------------------------------------
' PURPOSE
'   The open and save code of the Cover: the workbook opens on it, with its macro notice hidden
'   while macros run, and every saved file shows the notice again
'
' WHY THIS EXISTS
'   The Cover's notice says that macros are disabled. A reader who opens the file without macros
'   must see it; with macros enabled it is wrong, so the workbook hides it. Opening must leave
'   the workbook unchanged, with no save prompt
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Entry points, which the events of ThisWorkbook call:
'     - OpenOnCover            Workbook_Open: activates the Cover and hides the notice
'     - CoverNoticeBeforeSave  Workbook_BeforeSave: shows the notice for the save
'     - CoverNoticeAfterSave   Workbook_AfterSave: hides it again
'   For the tests:
'     - CoverNoticeShown       whether the notice's row is visible
'     - RestoreProcedureName   the name Application.OnTime runs after a cancelled Save As
'
' ERROR POLICY
'   Nothing here raises or stops an opening or a save: a step that fails is skipped, and a
'   notice left shown is hidden at the next opening
'
' DEPENDENCIES
'   The defined name Cover_Notice of this workbook; the Excel object model (Application,
'   ThisWorkbook, Range.EntireRow)
'
' NOTES
'   - Every entry point does nothing in an add-in, whose sheets are hidden, and in a workbook
'     without the name Cover_Notice, such as a hand-imported one
'   - Each change keeps ThisWorkbook.Saved, since hiding a row marks the workbook changed
'   - Option Private Module keeps every member out of the macro list; Application.OnTime and
'     Application.Run still find them by their workbook-qualified name
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The defined name of the notice, on the Cover
    Private Const NOTICE_NAME           As String = "Cover_Notice"  'Its cell, C2 of Cover

    'The procedure Application.OnTime runs after a save, qualified with the workbook's name
    Private Const RESTORE_PROCEDURE     As String = "KPR_UI_Cover.CoverNoticeAfterSave"    'Module and name

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Whether CoverNoticeBeforeSave showed a hidden notice, and the restore it scheduled
    Private mNoticeHiddenForSave        As Boolean                  'The notice was hidden before the save
    Private mNoticeRestoreAt            As Date                     'When the restore was scheduled; 0 for none
    Private mNoticeRestoreName          As String                   'The procedure it was scheduled with


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub OpenOnCover()

'
'------------------------------------------------------------------------------
'                   OPEN ON THE COVER WITH ITS NOTICE HIDDEN
'------------------------------------------------------------------------------
' PURPOSE
'   Activates the Cover and hides the row of its macro notice, keeping the workbook's Saved
'   flag
'
' WHY THIS EXISTS
'   The workbook opens on the Cover even when it was saved on another sheet, and the notice
'   that macros are disabled is wrong once they run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing in an add-in, in a workbook that is not the active one or has no window,
'     and in a workbook without the name NOTICE_NAME
'   - Turns events and screen updating off, activates the notice's sheet, hides its row, then
'     gives back events, screen updating and the Saved flag
'
' ERROR POLICY
'   Never raises and never stops the opening: a step that fails is skipped
'
' DEPENDENCIES
'   ThisWorkbook.Workbook_Open, NoticeCell, ShowCoverNotice
'
' NOTES
'   None
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Cover.OpenOnCover"

    Dim Notice          As Range        'The notice's cell; Nothing without one
    Dim WasSaved        As Boolean      'The workbook's Saved flag on entry
    Dim WasEvents       As Boolean      'Application.EnableEvents on entry
    Dim WasScreen       As Boolean      'Application.ScreenUpdating on entry

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Skip a step that fails: the opening goes on
        On Error Resume Next

'------------------------------------------------------------------------------
' VALIDATE STATE
'------------------------------------------------------------------------------
    'Skip an add-in, a workbook in the background and a workbook without a Cover
        If ThisWorkbook.IsAddin Then Exit Sub
        If Not Application.ActiveWorkbook Is ThisWorkbook Then Exit Sub
        If ThisWorkbook.Windows.Count = 0 Then Exit Sub
        Set Notice = NoticeCell()
        If Notice Is Nothing Then Exit Sub

'------------------------------------------------------------------------------
' OPEN ON THE COVER
'------------------------------------------------------------------------------
    'Keep the Saved flag, events and screen updating
        WasSaved = ThisWorkbook.Saved
        WasEvents = Application.EnableEvents
        WasScreen = Application.ScreenUpdating
        Application.EnableEvents = False
        Application.ScreenUpdating = False
    'Show the Cover without the notice
        Notice.Worksheet.Activate
        ShowCoverNotice False
    'Give back what was changed
        Application.ScreenUpdating = WasScreen
        Application.EnableEvents = WasEvents
        ThisWorkbook.Saved = WasSaved

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the reference and forget a skipped step
        Set Notice = Nothing
        Err.Clear

End Sub

Public Sub CoverNoticeBeforeSave()

'
'------------------------------------------------------------------------------
'                       SHOW THE MACRO NOTICE FOR A SAVE
'------------------------------------------------------------------------------
' PURPOSE
'   Before a save, shows the Cover's macro notice when it is hidden, and notes it, keeping the
'   Saved flag
'
' WHY THIS EXISTS
'   A reader who opens the saved file with macros disabled must see the notice
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Does nothing in an add-in
'   - Notes whether the notice is hidden
'   - When it is, shows it and schedules CoverNoticeAfterSave with Application.OnTime for when
'     Excel is idle again, so that a cancelled Save As, which raises no Workbook_AfterSave,
'     hides it again too
'
' ERROR POLICY
'   Never raises and never cancels the save: a notice left shown is hidden at the next opening
'
' DEPENDENCIES
'   ThisWorkbook.Workbook_BeforeSave, CoverNoticeShown, ShowCoverNotice, CancelNoticeRestore,
'   RestoreProcedureName; Application.OnTime
'
' NOTES
'   None
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Cover.CoverNoticeBeforeSave"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Skip a step that fails: the save goes on
        On Error Resume Next

'------------------------------------------------------------------------------
' SHOW FOR THE SAVE
'------------------------------------------------------------------------------
    'Skip an add-in
        If ThisWorkbook.IsAddin Then Exit Sub
    'Cancel a restore still pending from an earlier save
        CancelNoticeRestore
    'Show a hidden notice and schedule its restore
        mNoticeHiddenForSave = Not CoverNoticeShown()
        If mNoticeHiddenForSave Then
            ShowCoverNotice True
            mNoticeRestoreName = RestoreProcedureName()
            mNoticeRestoreAt = Now
            Application.OnTime mNoticeRestoreAt, mNoticeRestoreName
        End If
    'Forget a skipped step
        Err.Clear

End Sub

Public Sub CoverNoticeAfterSave()

'
'------------------------------------------------------------------------------
'                   HIDE THE MACRO NOTICE AGAIN AFTER A SAVE
'------------------------------------------------------------------------------
' PURPOSE
'   After a save, hides the Cover's macro notice again when CoverNoticeBeforeSave showed it,
'   and cancels the restore it scheduled, keeping the Saved flag
'
' WHY THIS EXISTS
'   The notice is for a reader without macros only, and a saved workbook must stay saved
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Cancels the scheduled restore, when one is pending
'   - Hides the notice when it was hidden before the save, then forgets it
'
' ERROR POLICY
'   Never raises
'
' DEPENDENCIES
'   ThisWorkbook.Workbook_AfterSave, the restore CoverNoticeBeforeSave schedules,
'   CancelNoticeRestore, ShowCoverNotice
'
' NOTES
'   The same procedure runs from Workbook_AfterSave and from Application.OnTime: whichever
'   runs second finds nothing to do
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Cover.CoverNoticeAfterSave"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Skip a step that fails
        On Error Resume Next

'------------------------------------------------------------------------------
' HIDE AGAIN
'------------------------------------------------------------------------------
    'Cancel the restore and hide the notice it was shown for
        CancelNoticeRestore
        If mNoticeHiddenForSave Then
            ShowCoverNotice False
        End If
    'Forget the save and a skipped step
        mNoticeHiddenForSave = False
        Err.Clear

End Sub

Public Function CoverNoticeShown() As Boolean

'
'------------------------------------------------------------------------------
'                      WHETHER THE MACRO NOTICE IS SHOWN
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether the row of the Cover's macro notice is visible
'
' WHY THIS EXISTS
'   The save code shows the notice only when it was hidden, and the tests read it
'
' INPUTS
'   None
'
' RETURNS
'   Boolean
'     True when the row of NOTICE_NAME is not hidden, or when there is no such name
'
' BEHAVIOR
'   Reads the row; nothing is changed
'
' ERROR POLICY
'   Never raises
'
' DEPENDENCIES
'   NoticeCell
'
' NOTES
'   None
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Cover.CoverNoticeShown"

    Dim Notice          As Range        'The notice's cell; Nothing without one

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the row; True without a notice
        Set Notice = NoticeCell()
        If Notice Is Nothing Then
            CoverNoticeShown = True
        Else
            CoverNoticeShown = Not Notice.EntireRow.Hidden
        End If
        Set Notice = Nothing

End Function

Public Function RestoreProcedureName() As String

'
'------------------------------------------------------------------------------
'                   NAME THE RESTORE FOR APPLICATION.ONTIME
'------------------------------------------------------------------------------
' PURPOSE
'   The workbook-qualified name of CoverNoticeAfterSave, as Application.OnTime and
'   Application.Run take it
'
' WHY THIS EXISTS
'   The restore must reach this workbook's procedure even when another open workbook has one of
'   the same name, and the tests run it by the same name
'
' INPUTS
'   None
'
' RETURNS
'   String
'     The workbook's name quoted, with an apostrophe in it doubled, then ! and RESTORE_PROCEDURE
'
' BEHAVIOR
'   None
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   ThisWorkbook.Name
'
' NOTES
'   A Save As renames the workbook; CancelNoticeRestore cancels with the name kept at scheduling
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Quote the workbook name as Excel requires
        RestoreProcedureName = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & RESTORE_PROCEDURE

End Function

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function NoticeCell() As Range

'
'------------------------------------------------------------------------------
'                            FIND THE NOTICE'S CELL
'------------------------------------------------------------------------------
' PURPOSE
'   The cell of the defined name NOTICE_NAME in this workbook
'
' WHY THIS EXISTS
'   A hand-imported workbook has no Cover: every entry point then does nothing
'
' INPUTS
'   None
'
' RETURNS
'   Range
'     The notice's cell, or Nothing when the name is missing or refers to no cell
'
' BEHAVIOR
'   Reads the name; nothing is changed
'
' ERROR POLICY
'   Never raises
'
' DEPENDENCIES
'   ThisWorkbook.Names
'
' NOTES
'   None
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Cover.NoticeCell"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the name; Nothing when it is missing
        On Error Resume Next
        Set NoticeCell = ThisWorkbook.Names(NOTICE_NAME).RefersToRange
        Err.Clear

End Function

Private Sub ShowCoverNotice( _
    ByVal Shown As Boolean)
'
'------------------------------------------------------------------------------
'                        SHOW OR HIDE THE MACRO NOTICE
'------------------------------------------------------------------------------
' PURPOSE
'   Shows or hides the row of NOTICE_NAME, keeping the Saved flag
'
' WHY THIS EXISTS
'   Hiding a row marks the workbook changed; the notice must not
'
' INPUTS
'   Shown
'     True to show the row, False to hide it
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Changes the row only when it differs, then gives back the Saved flag
'
' ERROR POLICY
'   Never raises: a row that cannot change stays as it is
'
' DEPENDENCIES
'   NoticeCell
'
' NOTES
'   No sheet of this workbook is protected, so the row changes without unprotecting
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Cover.ShowCoverNotice"

    Dim Notice          As Range        'The notice's cell; Nothing without one
    Dim WasSaved        As Boolean      'The workbook's Saved flag on entry

'------------------------------------------------------------------------------
' SHOW OR HIDE
'------------------------------------------------------------------------------
    'Change the row when it differs, and keep the Saved flag
        On Error Resume Next
        Set Notice = NoticeCell()
        If Not Notice Is Nothing Then
            If Notice.EntireRow.Hidden = Shown Then
                WasSaved = ThisWorkbook.Saved
                Notice.EntireRow.Hidden = Not Shown
                ThisWorkbook.Saved = WasSaved
            End If
        End If
        Set Notice = Nothing
        Err.Clear

End Sub

Private Sub CancelNoticeRestore()

'
'------------------------------------------------------------------------------
'                  CANCEL THE SCHEDULED RESTORE OF THE NOTICE
'------------------------------------------------------------------------------
' PURPOSE
'   Cancels the restore CoverNoticeBeforeSave scheduled, when one is pending, with the name it
'   was scheduled with
'
' WHY THIS EXISTS
'   After a save that raised Workbook_AfterSave the restore has nothing left to do
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Cancels the pending restore, then forgets it
'
' ERROR POLICY
'   Never raises: a restore that already ran cannot be cancelled, the expected case when the
'   restore itself calls this
'
' DEPENDENCIES
'   Application.OnTime
'
' NOTES
'   None
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Cover.CancelNoticeRestore"

'------------------------------------------------------------------------------
' CANCEL
'------------------------------------------------------------------------------
    'Cancel a pending restore, then forget it
        On Error Resume Next
        If mNoticeRestoreAt <> 0 Then
            Application.OnTime mNoticeRestoreAt, mNoticeRestoreName, , False
        End If
        mNoticeRestoreAt = 0
        mNoticeRestoreName = vbNullString
        Err.Clear

End Sub
