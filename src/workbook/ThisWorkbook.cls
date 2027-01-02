VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: ThisWorkbook
'------------------------------------------------------------------------------
' PURPOSE
'   The workbook's events: it opens on the Cover, and every save keeps the Cover's macro notice
'   in the saved file
'
' WHY THIS EXISTS
'   The Cover says that macros are disabled. With macros enabled the workbook hides that line,
'   and a reader who opens a saved file without macros must still see it
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Each event hands over to KPR_UI_Cover, which holds the code:
'     - Workbook_Open        OpenOnCover
'     - Workbook_BeforeSave  CoverNoticeBeforeSave
'     - Workbook_AfterSave   CoverNoticeAfterSave
'
' ERROR POLICY
'   None: the procedures of KPR_UI_Cover never raise, so no event stops an opening or a save
'
' DEPENDENCIES
'   KPR_UI_Cover
'
' NOTES
'   - tools/devbuild/build_workbook.py writes this module into ThisWorkbook. A hand import
'     pastes its code into ThisWorkbook, as INSTALLATION.md step 5 says
'   - In an add-in, and in a workbook without a Cover, every event does nothing
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------


'
'------------------------------------------------------------------------------
'
'                                    EVENTS
'
'------------------------------------------------------------------------------
'

Private Sub Workbook_Open()

'
'------------------------------------------------------------------------------
'                              OPEN ON THE COVER
'------------------------------------------------------------------------------
' PURPOSE
'   Opens the workbook on the Cover, with its macro notice hidden
'
' WHY THIS EXISTS
'   The workbook opens on the Cover even when it was saved on another sheet, and the notice is
'   wrong once macros run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls KPR_UI_Cover.OpenOnCover, which keeps the Saved flag
'
' ERROR POLICY
'   None: OpenOnCover never raises
'
' DEPENDENCIES
'   KPR_UI_Cover.OpenOnCover
'
' NOTES
'   None
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' OPEN
'------------------------------------------------------------------------------
    'Show the Cover without the notice
        KPR_UI_Cover.OpenOnCover

End Sub

Private Sub Workbook_BeforeSave( _
    ByVal SaveAsUI As Boolean, _
    Cancel As Boolean)
'
'------------------------------------------------------------------------------
'                       SHOW THE MACRO NOTICE FOR A SAVE
'------------------------------------------------------------------------------
' PURPOSE
'   Shows the Cover's macro notice in the file about to be saved
'
' WHY THIS EXISTS
'   A reader who opens the saved file without macros must see the notice
'
' INPUTS
'   SaveAsUI
'     Whether Excel shows the Save As dialog; not read
'
'   Cancel
'     Set to True to cancel the save; left as it is
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls KPR_UI_Cover.CoverNoticeBeforeSave, which keeps the Saved flag
'
' ERROR POLICY
'   None: CoverNoticeBeforeSave never raises and never cancels the save
'
' DEPENDENCIES
'   KPR_UI_Cover.CoverNoticeBeforeSave
'
' NOTES
'   Cancel is ByRef without the keyword, as Excel declares the event
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SHOW FOR THE SAVE
'------------------------------------------------------------------------------
    'Show the notice in the saved file
        KPR_UI_Cover.CoverNoticeBeforeSave

End Sub

Private Sub Workbook_AfterSave( _
    ByVal Success As Boolean)
'
'------------------------------------------------------------------------------
'                   HIDE THE MACRO NOTICE AGAIN AFTER A SAVE
'------------------------------------------------------------------------------
' PURPOSE
'   Hides the Cover's macro notice again once the file is saved
'
' WHY THIS EXISTS
'   The notice is for a reader without macros only
'
' INPUTS
'   Success
'     Whether the save succeeded; not read, since the notice is hidden again either way
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls KPR_UI_Cover.CoverNoticeAfterSave, which keeps the Saved flag
'
' ERROR POLICY
'   None: CoverNoticeAfterSave never raises
'
' DEPENDENCIES
'   KPR_UI_Cover.CoverNoticeAfterSave
'
' NOTES
'   None
'
' UPDATED
'   2027-01-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' HIDE AGAIN
'------------------------------------------------------------------------------
    'Hide the notice again
        KPR_UI_Cover.CoverNoticeAfterSave

End Sub
