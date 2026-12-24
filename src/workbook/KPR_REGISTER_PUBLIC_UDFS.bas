Attribute VB_Name = "KPR_REGISTER_PUBLIC_UDFS"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: KPR_REGISTER_PUBLIC_UDFS
'------------------------------------------------------------------------------
' PURPOSE
'   The Excel adapter that registers the 32 KPR_Dates_* worksheet functions with the host: a
'   category, a description and one description per argument in the Insert Function dialog.
'
' WHY THIS EXISTS
'   Excel shows a worksheet function in the Insert Function dialog only with what
'   Application.MacroOptions gives it. Reaching the host's registry touches the Excel object
'   model, which the facade and the core may not.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - RegisterFunctions        registers the 32 functions under the category CATEGORY_NAME
'     - UnregisterFunctions      returns the 32 functions to the User Defined category with no
'                                description
'     - TryRegisterFunction      registers one function by its name
'     - LastReport               the functions Excel refused at the last call, and why
'     - RegisteredName           the name of one function, by its position
'     - RegisteredArgumentCount  the number of arguments of one function, by its position
'   Registration is repeatable: every call sets the same options again, so no call adds an
'   entry.
'   The descriptions are the purposes and the argument texts of the facade's documentation,
'   which restate calculation contracts CALC-02 to CALC-14.
'
' ERROR POLICY
'   No member raises; a failure of one function is counted and reported by LastReport, never
'   raised, and the others are still processed.
'
' DEPENDENCIES
'   The Excel object model (Application.MacroOptions, ThisWorkbook.Name). Calculation
'   contracts: CALC-02 to CALC-14; public API: docs/PUBLIC_API.txt, [supported]
'
' NOTES
'   - The names are those of the facade: the functions are addressed through the workbook
'     that holds this module, never through the active workbook
'   - Excel keeps a category name until it closes: UnregisterFunctions empties the category
'     but cannot delete its name from the running session
'   - Excel limits a description to 255 characters
'   - Option Private Module keeps every member out of the Excel function list
'   - The report of the last call is kept in the module, so a reset of the VBA project
'     empties it
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    'The number of functions the module registers
    Public Const FUNCTION_COUNT As Long = 32    'The 32 KPR_Dates_* functions

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The category of the Insert Function dialog, and the User Defined category, where a
    'function with no registration stands
    Private Const CATEGORY_NAME         As String = "KPR Dates"     'Insert Function category
    Private Const CATEGORY_USER_DEFINED As Long = 15                'User Defined category

    'Argument descriptions that several functions share
    Private Const ARG_DATE              As String = _
        "A date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD text; a scalar, an array or a Range."    'Date
    Private Const ARG_YEAR_ONLY         As String = _
        "A calendar year, 1900 to 9999, never a date; a scalar, an array or a Range."    'Year, never a date
    Private Const ARG_YEAR              As String = _
        "A calendar year, 1900 to 9999; a scalar, an array or a Range."    'Year
    Private Const ARG_WEEK_BASE         As String = _
        "True: Monday is 1. False: Sunday is 1, as WEEKDAY. A Boolean, or Empty for the default; one cell or element at most, default True."    'WeekBase
    Private Const ARG_KEEP_EOM          As String = _
        "True: a month end moves to the target month's end. A Boolean, or Empty for the default; one cell or element at most, default False."    'Keep EOM
    Private Const ARG_MONTH             As String = _
        "A month, 1 to 12; a scalar, an array or a Range."    'Month
    Private Const ARG_WEEKDAY           As String = _
        "A weekday number, 1 to 7, in the weekday base; a scalar, an array or a Range."    'Weekday
    Private Const ARG_CALENDAR          As String = _
        "Codes or aliases, joined with + if several, and user holiday dates with an optional description beside each: a scalar, or a Range or array of one or two columns, read whole for the call."    'Calendar
    Private Const ARG_WEEKEND           As String = _
        "The weekend, with the convention of WORKDAY.INTL: 1 to 7, 11 to 17, or seven characters 0 or 1, Monday first; one cell or element at most, default 1, Saturday and Sunday."    'Weekend

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'What the last registration, unregistration or single registration was refused
    Private mLastReport                 As String           'Refused functions and why


'
'------------------------------------------------------------------------------
'
'                       WORKSHEET FUNCTION REGISTRATION
'
'------------------------------------------------------------------------------
'

Public Function RegisterFunctions() As Long

'
'------------------------------------------------------------------------------
'                            REGISTER THE FUNCTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   Registers the 32 worksheet functions: category, description and argument descriptions.
'
' WHY THIS EXISTS
'   The Insert Function dialog and the argument help read what MacroOptions stores.
'
' INPUTS
'   None
'
' RETURNS
'   Long
'     The number of functions registered, FUNCTION_COUNT when every one was.
'
' BEHAVIOR
'   Describes each function in turn and gives MacroOptions its category, description and
'   argument descriptions. A function that fails does not stop the others; LastReport names
'   it and the host's error.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   Describe, ApplyOptions, NoteRefusal
'
' NOTES
'   Repeatable: a second call sets the same options and changes nothing else
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_REGISTER_PUBLIC_UDFS.RegisterFunctions"

    Dim Index           As Long         'Position of the function, 1 to FUNCTION_COUNT
    Dim FunctionName    As String       'Name of the function
    Dim Summary         As String       'Description of the function
    Dim ArgTexts        As Variant      'Argument descriptions, Empty for none
    Dim Why             As String       'Why the host refused a function

'------------------------------------------------------------------------------
' REGISTER
'------------------------------------------------------------------------------
    'Start a new report
        mLastReport = vbNullString
    'Register every function, counting those the host accepted and reporting the others
        For Index = 1 To FUNCTION_COUNT
            Describe Index, FunctionName, Summary, ArgTexts
            If ApplyOptions(FunctionName, Summary, CATEGORY_NAME, ArgTexts, Why) Then
                RegisterFunctions = RegisterFunctions + 1
            Else
                NoteRefusal FunctionName, Why
            End If
        Next Index

End Function

Public Function UnregisterFunctions() As Long

'
'------------------------------------------------------------------------------
'                           UNREGISTER THE FUNCTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the 32 worksheet functions to the User Defined category with no description.
'
' WHY THIS EXISTS
'   A workbook that is closed, or a template that is removed, must not leave descriptions
'   behind in the dialog.
'
' INPUTS
'   None
'
' RETURNS
'   Long
'     The number of functions cleared, FUNCTION_COUNT when every one was.
'
' BEHAVIOR
'   Describes each function in turn, replaces its category with the User Defined category,
'   its description with an empty text and each argument description with an empty text. A
'   function that fails does not stop the others; LastReport names it and the host's error.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   Describe, ApplyOptions, NoteRefusal
'
' NOTES
'   Repeatable. The category name stays in the list until Excel closes
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_REGISTER_PUBLIC_UDFS.UnregisterFunctions"

    Dim Index           As Long         'Position of the function, 1 to FUNCTION_COUNT
    Dim Position        As Long         'Position of an argument
    Dim FunctionName    As String       'Name of the function
    Dim Summary         As String       'Description of the function
    Dim ArgTexts        As Variant      'Argument descriptions, Empty for none
    Dim Why             As String       'Why the host refused a function

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Start a new report
        mLastReport = vbNullString
    'Clear every function, counting those the host accepted and reporting the others
        For Index = 1 To FUNCTION_COUNT
            Describe Index, FunctionName, Summary, ArgTexts
            If Not IsEmpty(ArgTexts) Then
                For Position = LBound(ArgTexts) To UBound(ArgTexts)
                    ArgTexts(Position) = vbNullString
                Next Position
            End If
            If ApplyOptions(FunctionName, vbNullString, CATEGORY_USER_DEFINED, ArgTexts, Why) Then
                UnregisterFunctions = UnregisterFunctions + 1
            Else
                NoteRefusal FunctionName, Why
            End If
        Next Index

End Function

Public Function TryRegisterFunction(ByVal FunctionName As String) As Boolean

'
'------------------------------------------------------------------------------
'                            REGISTER ONE FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Registers one function by its name and says whether the host accepted it.
'
' WHY THIS EXISTS
'   A refusal of the host must be reported by name; a test reaches that path with a name the
'   host cannot find, without a dialog.
'
' INPUTS
'   FunctionName
'     The name of a function; one of the 32 gets its description and argument descriptions,
'     any other name only the category.
'
' RETURNS
'   Boolean
'     True when the host accepted the options; False otherwise, with LastReport naming the
'     function and the host's error.
'
' BEHAVIOR
'   Starts a new report, finds the function among the 32, ignoring case, and gives
'   MacroOptions its category, description and argument descriptions, or the category alone
'   for a name outside the 32.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   Describe, ApplyOptions, NoteRefusal
'
' NOTES
'   None
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_REGISTER_PUBLIC_UDFS.TryRegisterFunction"

    Dim Index           As Long         'Position of a function, 1 to FUNCTION_COUNT
    Dim Known           As String       'Name of the function at that position
    Dim Summary         As String       'Description of the function
    Dim ArgTexts        As Variant      'Argument descriptions, Empty for none
    Dim Why             As String       'Why the host refused the function

'------------------------------------------------------------------------------
' REGISTER
'------------------------------------------------------------------------------
    'Start a new report
        mLastReport = vbNullString
    'Describe one of the 32 functions; any other name keeps no description
        For Index = 1 To FUNCTION_COUNT
            Describe Index, Known, Summary, ArgTexts
            If VBA.StrComp(Known, FunctionName, vbTextCompare) = 0 Then Exit For
        Next Index
        If Index > FUNCTION_COUNT Then
            Summary = vbNullString
            ArgTexts = Empty
        End If
    'Register it and report a refusal
        TryRegisterFunction = ApplyOptions(FunctionName, Summary, CATEGORY_NAME, ArgTexts, Why)
        If Not TryRegisterFunction Then NoteRefusal FunctionName, Why

End Function

Public Function LastReport() As String

'
'------------------------------------------------------------------------------
'                      SAY WHAT THE LAST CALL WAS REFUSED
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the functions the host refused at the last registration, unregistration or
'   single registration, each with the host's error.
'
' WHY THIS EXISTS
'   A count tells that something was refused; the report tells what, and why.
'
' INPUTS
'   None
'
' RETURNS
'   String
'     "<name>: error <number> (<description>)" per refused function, separated by "; "; an
'     empty text when the host accepted every function, or before any call.
'
' BEHAVIOR
'   None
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
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the report of the last call
        LastReport = mLastReport

End Function

Public Function RegisteredName(ByVal Index As Long) As String

'
'------------------------------------------------------------------------------
'                          NAME A REGISTERED FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of the function at one position of the registration list.
'
' WHY THIS EXISTS
'   The menus of KPR_UI_Actions list the functions this module registers, so the list is written
'   once, in Describe.
'
' INPUTS
'   Index
'     The position of the function, 1 to FUNCTION_COUNT.
'
' RETURNS
'   String
'     The function name, such as KPR_Dates_EndOfMonth; an empty text for a position outside
'     1 to FUNCTION_COUNT.
'
' BEHAVIOR
'   Reads the name from Describe.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   Describe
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
    Const PROC_NAME     As String = "KPR_REGISTER_PUBLIC_UDFS.RegisteredName"

    Dim Summary         As String       'Description of the function, not used
    Dim ArgTexts        As Variant      'Argument descriptions, not used

'------------------------------------------------------------------------------
' DESCRIBE
'------------------------------------------------------------------------------
    'Read the name at that position
        Describe Index, RegisteredName, Summary, ArgTexts

End Function

Public Function RegisteredArgumentCount(ByVal Index As Long) As Long

'
'------------------------------------------------------------------------------
'                      COUNT THE ARGUMENTS OF A FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of arguments of the function at one position of the registration list.
'
' WHY THIS EXISTS
'   KPR_UI_Actions opens the Function Arguments dialog only for a function that has arguments.
'
' INPUTS
'   Index
'     The position of the function, 1 to FUNCTION_COUNT.
'
' RETURNS
'   Long
'     The number of arguments, optional ones included; 0 for a function with none and for a
'     position outside 1 to FUNCTION_COUNT.
'
' BEHAVIOR
'   Counts the argument descriptions Describe gives, one per argument.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   Describe
'
' NOTES
'   tests/test_register_contract.py keeps one description per argument of the signature
'
' UPDATED
'   2026-11-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_REGISTER_PUBLIC_UDFS.RegisteredArgumentCount"

    Dim FunctionName    As String       'Name of the function, not used
    Dim Summary         As String       'Description of the function, not used
    Dim ArgTexts        As Variant      'Argument descriptions, Empty for none

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Count one argument per description
        Describe Index, FunctionName, Summary, ArgTexts
        If IsEmpty(ArgTexts) Then Exit Function
        RegisteredArgumentCount = UBound(ArgTexts) - LBound(ArgTexts) + 1

End Function

Private Sub Describe( _
    ByVal Index As Long, _
    ByRef FunctionName As String, _
    ByRef Summary As String, _
    ByRef ArgTexts As Variant)
'
'------------------------------------------------------------------------------
'                             DESCRIBE A FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Gives the name, the description and the argument descriptions of one function.
'
' WHY THIS EXISTS
'   The texts are written once, in signature order, and both procedures read them.
'
' INPUTS
'   Index
'     The position of the function, 1 to FUNCTION_COUNT, in the order of docs/PUBLIC_API.txt.
'
'   FunctionName, Summary, ArgTexts (ByRef, output)
'     The function name, its description and one description per argument, in signature
'     order; ArgTexts is Empty for a function with no argument.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Selects the function by its position. The descriptions are the purposes and the argument
'   texts of the facade's documentation.
'
' ERROR POLICY
'   Does not raise. An Index outside 1 to FUNCTION_COUNT returns an empty name.
'
' DEPENDENCIES
'   None
'
' NOTES
'   - A description holds at most 255 characters, the limit of the host
'   - tests/test_register_contract.py compares every text with the facade and its signature
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'An unknown position describes nothing
        FunctionName = vbNullString
        Summary = vbNullString
        ArgTexts = Empty

'------------------------------------------------------------------------------
' DESCRIBE
'------------------------------------------------------------------------------
    'Select the function
        Select Case Index
            Case 1
                FunctionName = "KPR_Dates_DayOfWeek"
                Summary = "Returns the number of the weekday of a date, 1 to 7, Monday-based by default."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    ARG_WEEK_BASE)
            Case 2
                FunctionName = "KPR_Dates_DaysInMonth"
                Summary = "Returns the number of days of the month that holds a date."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 3
                FunctionName = "KPR_Dates_DaysInYear"
                Summary = "Returns the number of days of a calendar year."
                ArgTexts = VBA.Array( _
                    ARG_YEAR_ONLY)
            Case 4
                FunctionName = "KPR_Dates_BeginOfMonth"
                Summary = "Returns the first day of the month that holds a date."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 5
                FunctionName = "KPR_Dates_EndOfMonth"
                Summary = "Returns the last day of the month that holds a date."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 6
                FunctionName = "KPR_Dates_BeginOfQuarter"
                Summary = "Returns the first day of the calendar quarter that holds a date."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 7
                FunctionName = "KPR_Dates_EndOfQuarter"
                Summary = "Returns the last day of the calendar quarter that holds a date."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 8
                FunctionName = "KPR_Dates_BeginOfYear"
                Summary = "Returns 1 January of the year that holds a date."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 9
                FunctionName = "KPR_Dates_EndOfYear"
                Summary = "Returns 31 December of the year that holds a date."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 10
                FunctionName = "KPR_Dates_IsMonthEnd"
                Summary = "Reports whether a date is the last day of its month."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 11
                FunctionName = "KPR_Dates_IsQuarterEnd"
                Summary = "Reports whether a date is the last day of its calendar quarter."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 12
                FunctionName = "KPR_Dates_IsYearEnd"
                Summary = "Reports whether a date is 31 December."
                ArgTexts = VBA.Array( _
                    ARG_DATE)
            Case 13
                FunctionName = "KPR_Dates_IsLeapYear"
                Summary = "Reports whether a calendar year is a Gregorian leap year."
                ArgTexts = VBA.Array( _
                    ARG_YEAR_ONLY)
            Case 14
                FunctionName = "KPR_Dates_AddDays"
                Summary = "Moves a date by a signed number of calendar days."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "A signed whole number of days; a scalar, an array or a Range.")
            Case 15
                FunctionName = "KPR_Dates_AddWeeks"
                Summary = "Moves a date by a signed number of weeks of seven calendar days."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "A signed whole number of weeks; a scalar, an array or a Range.")
            Case 16
                FunctionName = "KPR_Dates_AddMonths"
                Summary = "Moves a date by a signed number of months, clipping a day that the target month lacks."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "A signed whole number of months; a scalar, an array or a Range.", _
                    ARG_KEEP_EOM)
            Case 17
                FunctionName = "KPR_Dates_AddYears"
                Summary = "Moves a date by a signed number of years, as twelve months each."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "A signed whole number of years; a scalar, an array or a Range.", _
                    ARG_KEEP_EOM)
            Case 18
                FunctionName = "KPR_Dates_NthWeekdayOfMonth"
                Summary = "Returns the date of the nth given weekday of a month."
                ArgTexts = VBA.Array( _
                    ARG_YEAR, _
                    ARG_MONTH, _
                    ARG_WEEKDAY, _
                    "The occurrence, 1 to 5; a scalar, an array or a Range.", _
                    ARG_WEEK_BASE)
            Case 19
                FunctionName = "KPR_Dates_LastWeekdayOfMonth"
                Summary = "Returns the date of the last given weekday of a month."
                ArgTexts = VBA.Array( _
                    ARG_YEAR, _
                    ARG_MONTH, _
                    ARG_WEEKDAY, _
                    ARG_WEEK_BASE)
            Case 20
                FunctionName = "KPR_Dates_PillarFromDates"
                Summary = "Returns the pillar token that labels the interval between two dates, rounded to a curve bucket."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    ARG_DATE, _
                    "NEAREST, FLOOR or CEILING, in any case. Text, or Empty for the default; one cell or element at most, default NEAREST.")
            Case 21
                FunctionName = "KPR_Dates_DateFromPillar"
                Summary = "Returns the date that a pillar token names from a start date."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "A pillar token, such as 3M, 1Y6M, 2W3D, ON or TN; a scalar, an array or a Range.")
            Case 22
                FunctionName = "KPR_Dates_HostDateSystem"
                Summary = "Returns the date system of the calling workbook: 1900 or 1904."
                ArgTexts = Empty
            Case 23
                FunctionName = "KPR_Dates_IsWeekend"
                Summary = "Tests whether a date falls on a closed weekday of the weekend."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    ARG_WEEKEND)
            Case 24
                FunctionName = "KPR_Dates_IsHoliday"
                Summary = "Tests whether a date is a holiday of a calendar."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    ARG_CALENDAR)
            Case 25
                FunctionName = "KPR_Dates_IsBusinessDay"
                Summary = "Tests whether a date is a business day: neither on the weekend nor a holiday of the calendar."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    ARG_CALENDAR, _
                    ARG_WEEKEND)
            Case 26
                FunctionName = "KPR_Dates_AddBusinessDays"
                Summary = "Returns the date a signed number of business days away."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "A signed whole number of business days; a scalar, an array or a Range.", _
                    ARG_CALENDAR, _
                    ARG_WEEKEND)
            Case 27
                FunctionName = "KPR_Dates_BusinessDaysBetween"
                Summary = "Returns the signed number of business days from one date to another."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "A date, read as StartDate.", _
                    ARG_CALENDAR, _
                    ARG_WEEKEND)
            Case 28
                FunctionName = "KPR_Dates_RollDate"
                Summary = "Returns a date moved to a business day by a business day convention."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    "FOLLOWING, MODFOLLOWING, PRECEDING, MODPRECEDING or NONE, or one of their aliases, without letter case: one cell or element, read for the whole call.", _
                    ARG_CALENDAR, _
                    ARG_WEEKEND)
            Case 29
                FunctionName = "KPR_Dates_Calendars"
                Summary = "Returns the built-in calendars: one row per code, with its description."
                ArgTexts = Empty
            Case 30
                FunctionName = "KPR_Dates_CalendarAliases"
                Summary = "Returns the aliases of the built-in calendars: one row per alias, with the code it names."
                ArgTexts = Empty
            Case 31
                FunctionName = "KPR_Dates_Holidays"
                Summary = "Lists the holidays of a calendar from one date to another, both included, with their names."
                ArgTexts = VBA.Array( _
                    ARG_CALENDAR, _
                    "The first date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD text; one cell or element.", _
                    "The last date, read as StartDate.")
            Case 32
                FunctionName = "KPR_Dates_HolidayName"
                Summary = "Returns the name of the holiday on a date under a calendar."
                ArgTexts = VBA.Array( _
                    ARG_DATE, _
                    ARG_CALENDAR)
            Case Else
                'An unknown position describes nothing: the empty texts above stand
        End Select

End Sub

Private Function ApplyOptions( _
    ByVal FunctionName As String, _
    ByVal Summary As String, _
    ByVal Category As Variant, _
    ByRef ArgTexts As Variant, _
    ByRef Why As String) As Boolean
'
'------------------------------------------------------------------------------
'                        SET THE OPTIONS OF A FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Gives one function its options in the host.
'
' WHY THIS EXISTS
'   Both registration and unregistration reach MacroOptions the same way, and a host refusal
'   must become a result, not an error.
'
' INPUTS
'   FunctionName
'     The name of a function of the facade.
'
'   Summary
'     The description; an empty text clears it.
'
'   Category
'     A category name or number.
'
'   ArgTexts
'     One description per argument, or Empty for a function with no argument.
'
'   Why
'     Receives why the options were refused: the host's error, or that the name is empty;
'     an empty text when they were accepted.
'
' RETURNS
'   Boolean
'     True when the host accepted the options; False when it refused them or the name is empty.
'
' BEHAVIOR
'   Addresses the function through the workbook that holds this module, with the name quoted
'   as a reference, and calls Application.MacroOptions. Arguments are passed only when the
'   function has some.
'
' ERROR POLICY
'   Does not raise. A host error is False, its number and description go to Why, and Err is
'   cleared.
'
' DEPENDENCIES
'   Application.MacroOptions, ThisWorkbook.Name
'
' NOTES
'   Excel refuses more argument descriptions than the function has arguments
'
' UPDATED
'   2026-11-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_REGISTER_PUBLIC_UDFS.ApplyOptions"

    Dim Macro           As String       'Workbook-qualified name of the function

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Refuse an empty name, and contain any host error
        ApplyOptions = False
        Why = vbNullString
        If Len(FunctionName) = 0 Then
            Why = "no function name"
            Exit Function
        End If
        On Error GoTo Refused

'------------------------------------------------------------------------------
' APPLY
'------------------------------------------------------------------------------
    'Address the function through this workbook, never the active one
        Macro = "'" & VBA.Replace(ThisWorkbook.Name, "'", "''") & "'!" & FunctionName

    'Set the options; a function with no argument gets none
        If IsEmpty(ArgTexts) Then
            Application.MacroOptions Macro:=Macro, Description:=Summary, Category:=Category
        Else
            Application.MacroOptions Macro:=Macro, Description:=Summary, Category:=Category, _
                ArgumentDescriptions:=ArgTexts
        End If
        ApplyOptions = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Refused:
    'The host refused the options: keep its error
        Why = "error " & VBA.CStr(Err.Number) & " (" & Err.Description & ")"
        Err.Clear
        ApplyOptions = False

End Function

Private Sub NoteRefusal(ByVal FunctionName As String, ByVal Why As String)

'
'------------------------------------------------------------------------------
'                         ADD A REFUSAL TO THE REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Adds one refused function and why to the report of the current call.
'
' WHY THIS EXISTS
'   Every call reports its refusals in the same form.
'
' INPUTS
'   FunctionName
'     The refused function.
'
'   Why
'     Why it was refused, as ApplyOptions gives it.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Appends "<name>: <why>" to the report, after "; " when it holds a refusal already.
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
'   2026-12-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Separate the refusals with "; "
        If VBA.Len(mLastReport) > 0 Then mLastReport = mLastReport & "; "
        mLastReport = mLastReport & FunctionName & ": " & Why

End Sub
