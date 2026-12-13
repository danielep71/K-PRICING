Attribute VB_Name = "KPR_UI_Ribbon"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: KPR_UI_Ribbon
'------------------------------------------------------------------------------
' PURPOSE
'   The callbacks of the workbook's Ribbon tab, src/workbook/customUI14.xml, and the menu of
'   its Functions button.
'
' WHY THIS EXISTS
'   Excel calls a Ribbon callback by its name. Each callback hands the clicked control's tag to
'   KPR_UI_Actions or builds a menu from its lists; none holds an action of its own.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Callbacks the XML names:
'     - RibbonOnLoad                 onLoad of the tab: keeps the Ribbon object
'     - RibbonOnAction               onAction of every button: runs the tag's action
'     - RibbonGetFunctions           getContent of the Functions menu
'     - RibbonGetDevelopmentVisible  getVisible of the Development group
'   Other entry points:
'     - RefreshRibbon                invalidates the tab, so that Excel asks again for its
'                                    dynamic content and visibility
'     - BuildFunctionMenu            the menu XML of the Functions button, for the callback
'                                    and the tests
'
' ERROR POLICY
'   No callback raises: Excel would show an error for the whole tab. A menu that cannot be
'   built shows one disabled item, and a group whose visibility cannot be read stays hidden.
'
' DEPENDENCIES
'   KPR_UI_Actions; the Office library types IRibbonControl and IRibbonUI
'
' NOTES
'   - The Ribbon is Office 2010's, schema customUI/2009/07. Control ids start with KPR_ and
'     stay stable; icons are built-in imageMso names. tools/check_ribbon.py checks the XML
'     and that every callback it names is a Public Sub of this module with the signature
'     Office calls
'   - The Functions menu is a dynamicMenu with invalidateContentOnDrop, so Excel asks for its
'     content each time it opens. RibbonOnLoad keeps the Ribbon object so that
'     RefreshRibbon can redraw the rest of the tab, such as the Development group, after a
'     change; a reset of the VBA project loses it, and RefreshRibbon then does nothing
'   - No Option Private Module: Excel finds the callbacks by name. Every public member is a
'     Sub with arguments, so none shows in the macro list or the function list
'
' UPDATED
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The namespace of the menu XML a getContent callback returns
    Private Const CUSTOMUI_NS           As String = "http://schemas.microsoft.com/office/2009/07/customui"    'customUI 2009/07

    'The onAction callback of every button of the Functions menu
    Private Const ON_ACTION             As String = "RibbonOnAction"    'This module's callback

    'The id prefix of a function's button in the Functions menu
    Private Const FUNCTION_ID           As String = "KPR_Fn_"           'Followed by the name

    'The id prefix of a group's submenu in the Functions menu
    Private Const GROUP_ID              As String = "KPR_Grp_"          'Followed by its number

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'The Ribbon object Excel passes to RibbonOnLoad
    Private mRibbon                     As IRibbonUI        'Nothing until the tab loads


'
'------------------------------------------------------------------------------
'
'                                  CALLBACKS
'
'------------------------------------------------------------------------------
'

Public Sub RibbonOnLoad(ByVal Ribbon As IRibbonUI)

'
'------------------------------------------------------------------------------
'                            KEEP THE RIBBON OBJECT
'------------------------------------------------------------------------------
' PURPOSE
'   Keeps the Ribbon object that Excel passes when it loads the tab.
'
' WHY THIS EXISTS
'   Only that object can invalidate the tab, which RefreshRibbon does.
'
' INPUTS
'   Ribbon
'     The tab's Ribbon object, from Excel.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores the object in mRibbon.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   None
'
' NOTES
'   The onLoad callback of the customUI element of src/workbook/customUI14.xml
'
' UPDATED
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' STORE REFERENCES
'------------------------------------------------------------------------------
    'Keep the Ribbon object for RefreshRibbon
        Set mRibbon = Ribbon

End Sub

Public Sub RefreshRibbon(ByRef Refreshed As Boolean)

'
'------------------------------------------------------------------------------
'                                REDRAW THE TAB
'------------------------------------------------------------------------------
' PURPOSE
'   Invalidates the tab, so that Excel asks again for its dynamic content and visibility.
'
' WHY THIS EXISTS
'   A change after the tab loaded, such as the test modules being loaded into a running
'   workbook, shows only once Excel redraws the tab.
'
' INPUTS
'   Refreshed (ByRef, output)
'     Receives True when the tab was invalidated; False when the Ribbon object was never
'     kept, or was lost, or Excel refused.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls Invalidate on the Ribbon object that RibbonOnLoad kept; does nothing without one.
'
' ERROR POLICY
'   Does not raise. An error of Invalidate is False, and Err is cleared.
'
' DEPENDENCIES
'   IRibbonUI.Invalidate
'
' NOTES
'   A Sub with an output argument, so that it shows in neither the macro list nor the
'   function list
'
' UPDATED
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Ribbon.RefreshRibbon"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Nothing is redrawn until Excel accepts, and an error of Excel is False
        Refreshed = False
        On Error GoTo Refused

'------------------------------------------------------------------------------
' REFRESH
'------------------------------------------------------------------------------
    'Without the Ribbon object there is nothing to invalidate
        If mRibbon Is Nothing Then Exit Sub
    'Ask Excel to redraw the tab
        mRibbon.Invalidate
        Refreshed = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Refused:
    'Excel refused: the tab stays as it is
        Err.Clear ' Error discarded by design: style-ignore: ErrorCapture
        Refreshed = False

End Sub

Public Sub RibbonOnAction(ByVal Control As IRibbonControl)

'
'------------------------------------------------------------------------------
'                            RUN A BUTTON'S ACTION
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the action the clicked button's tag names.
'
' WHY THIS EXISTS
'   Every button of the tab, those of the Functions menu included, stores its action text in
'   its tag, as the toolbar stores it in a button's Parameter.
'
' INPUTS
'   Control
'     The clicked button.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Hands the tag to KPR_UI_Actions.RunAction.
'
' ERROR POLICY
'   Does not raise: KPR_UI_Actions.RunAction reports every failure itself.
'
' DEPENDENCIES
'   KPR_UI_Actions.RunAction
'
' NOTES
'   None
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run the action text held in the tag
        KPR_UI_Actions.RunAction Control.Tag

End Sub

Public Sub RibbonGetFunctions(ByVal Control As IRibbonControl, ByRef Content As Variant)

'
'------------------------------------------------------------------------------
'                           BUILD THE FUNCTIONS MENU
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the content of the Functions menu: one button per function.
'
' WHY THIS EXISTS
'   The menu is built from KPR_UI_Actions.FunctionNames, the list the toolbar reads, so the two
'   surfaces list the same functions.
'
' INPUTS
'   Control
'     The Functions menu; not read.
'
'   Content (ByRef, output)
'     Receives the menu XML.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Returns what BuildFunctionMenu builds.
'
' ERROR POLICY
'   Does not raise: BuildFunctionMenu returns one disabled item when it cannot build the menu.
'
' DEPENDENCIES
'   BuildFunctionMenu
'
' NOTES
'   None
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Ribbon.RibbonGetFunctions"

    Dim Xml             As String       'The menu XML

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Return the menu XML
        BuildFunctionMenu Xml
        Content = Xml

End Sub

Public Sub RibbonGetDevelopmentVisible(ByVal Control As IRibbonControl, ByRef Visible As Variant)

'
'------------------------------------------------------------------------------
'                      SHOW THE DEVELOPMENT GROUP OR NOT
'------------------------------------------------------------------------------
' PURPOSE
'   Shows the Development group only in a development build.
'
' WHY THIS EXISTS
'   Its button runs the test modules, which a production build does not hold.
'
' INPUTS
'   Control
'     The Development group; not read.
'
'   Visible (ByRef, output)
'     Receives True when the test modules are part of this build.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Returns KPR_UI_Actions.TestsAvailable.
'
' ERROR POLICY
'   Does not raise: KPR_UI_Actions.TestsAvailable is False when it cannot tell.
'
' DEPENDENCIES
'   KPR_UI_Actions.TestsAvailable
'
' NOTES
'   Excel asks once, when it loads the tab
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ANSWER
'------------------------------------------------------------------------------
    'Show the group when the test modules are loaded
        Visible = KPR_UI_Actions.TestsAvailable()

End Sub

'
'------------------------------------------------------------------------------
'
'                                  MENU XML
'
'------------------------------------------------------------------------------
'

Public Sub BuildFunctionMenu(ByRef Xml As String)

'
'------------------------------------------------------------------------------
'                         WRITE THE FUNCTIONS MENU XML
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the XML of the Functions menu: one submenu per group of functions, with one
'   button per function, in menu order.
'
' WHY THIS EXISTS
'   RibbonGetFunctions returns it to Excel, and the tests read it without a Ribbon.
'
' INPUTS
'   Xml (ByRef, output)
'     Receives a menu element of the customUI namespace.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Each group of KPR_UI_Actions.FunctionGroups is a menu element with the id GROUP_ID and its
'   number, and the group as its label. Each button has the id FUNCTION_ID and the function
'   name, the name as its label, the action text KPR_UI_Actions.ACTION_FUNCTION and the name
'   as its tag, and RibbonOnAction as its onAction. When the groups cannot be read, the menu
'   holds one disabled button.
'
' ERROR POLICY
'   Does not raise. A failure gives the menu with the disabled button, and Err is cleared.
'
' DEPENDENCIES
'   KPR_UI_Actions.FunctionGroups, KPR_UI_Actions.GroupFunctions,
'   KPR_UI_Actions.ACTION_FUNCTION, MenuButton, XmlText
'
' NOTES
'   A Sub with an output argument, not a Function, so that it does not show in Excel's
'   function list
'
' UPDATED
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_UI_Ribbon.BuildFunctionMenu"

    Dim Groups          As Variant      'The groups of functions
    Dim Index           As Long         'Groups cursor
    Dim Item            As Variant      'Names cursor
    Dim Buttons         As String       'The buttons of one group
    Dim Body            As String       'The submenus

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'A failure gives the menu with the disabled button
        On Error GoTo Unavailable

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'One submenu per group, one button per function, from the lists the toolbar reads
        Groups = KPR_UI_Actions.FunctionGroups()
        For Index = LBound(Groups) To UBound(Groups)
            Buttons = vbNullString
            For Each Item In KPR_UI_Actions.GroupFunctions(VBA.CStr(Groups(Index)))
                Buttons = Buttons & MenuButton(FUNCTION_ID & VBA.CStr(Item), VBA.CStr(Item), _
                    KPR_UI_Actions.ACTION_FUNCTION & VBA.CStr(Item))
            Next Item
            Body = Body & "<menu id=""" & GROUP_ID & VBA.CStr(Index + 1) & """ label=""" & _
                XmlText(VBA.CStr(Groups(Index))) & """>" & Buttons & "</menu>"
        Next Index
        If VBA.Len(Body) = 0 Then GoTo Unavailable
        Xml = "<menu xmlns=""" & CUSTOMUI_NS & """>" & Body & "</menu>"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Unavailable:
    'One disabled button tells the user why the menu is empty
        Err.Clear ' Error discarded by design: style-ignore: ErrorCapture
        Xml = "<menu xmlns=""" & CUSTOMUI_NS & """><button id=""KPR_Fn_None"" " & _
            "label=""Not available"" enabled=""false""/></menu>"

End Sub

Private Function MenuButton( _
    ByVal Id As String, _
    ByVal Label As String, _
    ByVal Action As String) As String
'
'------------------------------------------------------------------------------
'                             WRITE A MENU BUTTON
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one button element of a dynamic menu.
'
' WHY THIS EXISTS
'   Every text that goes into an attribute is escaped the same way.
'
' INPUTS
'   Id
'     The control id: letters, digits and underscores.
'
'   Label
'     The text the menu shows.
'
'   Action
'     The action text, stored in the tag.
'
' RETURNS
'   String
'     A button element with RibbonOnAction as its onAction.
'
' BEHAVIOR
'   None
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   XmlText
'
' NOTES
'   None
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Build the element with its escaped texts
        MenuButton = "<button id=""" & XmlText(Id) & """ label=""" & XmlText(Label) & _
            """ tag=""" & XmlText(Action) & """ onAction=""" & ON_ACTION & """/>"

End Function

Private Function XmlText(ByVal Text As String) As String

'
'------------------------------------------------------------------------------
'                           ESCAPE AN ATTRIBUTE TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a text that can stand between double quotes in an XML attribute.
'
' WHY THIS EXISTS
'   A label or a tag with an ampersand, an angle bracket or a quote would break the menu.
'
' INPUTS
'   Text
'     The text.
'
' RETURNS
'   String
'     The text with &, <, > and " replaced by their entities.
'
' BEHAVIOR
'   Escapes the ampersand first, so that the entities written after it stay intact.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ESCAPE
'------------------------------------------------------------------------------
    'Escape the ampersand first, then the brackets and the quote
        XmlText = VBA.Replace(Text, "&", "&amp;")
        XmlText = VBA.Replace(XmlText, "<", "&lt;")
        XmlText = VBA.Replace(XmlText, ">", "&gt;")
        XmlText = VBA.Replace(XmlText, """", "&quot;")

End Function
