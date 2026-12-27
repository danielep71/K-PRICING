Attribute VB_Name = "KPR_DATES_CALENDAR_LISTS"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: KPR_DATES_CALENDAR_LISTS
'------------------------------------------------------------------------------
' PURPOSE
'   The calendar listing worksheet functions: the built-in calendars, their
'   aliases, the holidays of a calendar between two dates and the name of
'   the holiday on a date.
'
' WHY THIS EXISTS
'   A worksheet calls these functions by name. Each one checks the calling
'   workbook, reads its arguments in the order and with the rules of the
'   calculation contracts, and returns its result or an Excel error. No
'   calendar algorithm lives here: CORE_Calendars holds the codes table,
'   CORE_BusinessDays and CJointCalendar list and name the holidays,
'   CORE_Parse reads values, CORE_Array and M_Ranges handle shapes, and
'   M_Host reads the host.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Each function stores its value arguments in signature order and calls
'   EvaluateCall, which runs the stages of the calculation contracts, Arrays
'   and evaluation:
'     1. the host rule (M_Host.TryCheckHost); a list with no value argument
'        holds no date, so only HOST_UNRESOLVED refuses it;
'     2. the shape of every value argument, then of Calendar, from type and
'        dimensions alone; KPR_Dates_Holidays takes no array at StartDate or
'        EndDate;
'     3. Calendar, read whole for the call;
'     4. the capacity, from the dimensions alone;
'     5. the read of every value argument;
'     6. the list of holidays, or the name at each position, by rows.
'
' ERROR POLICY
'   No function raises to the worksheet. Every rejection is an Excel error
'   built by CORE_Err.ErrForCondition, or an error passed in, returned
'   unchanged. A runtime error that a contract-conforming call cannot cause
'   is contained as #VALUE!: reaching it is a defect.
'
' DEPENDENCIES
'   CORE_Calendars, CORE_BusinessDays, CJointCalendar, CORE_Err, CORE_Parse,
'   CORE_Array, M_Ranges, M_Host. Calculation contracts:
'   docs/methodology/CALCULATION_CONTRACTS.md, CALC-16 and the common rules;
'   data contract: docs/methodology/DATA_CONTRACT.md, Calendar arguments
'
' NOTES
'   - The public functions are exactly the four names of
'     docs/PUBLIC_API.txt for this module, [supported]. Every other member is
'     Private
'   - No function is volatile: a calendar's holidays are fixed by its rules
'   - The facade never reads a Range: it passes every argument to M_Ranges
'     unread
'   - The joint calendar belongs to one call and is dropped with it
'   - The module is not named KPR_DATES_CALENDARS: VBA names are
'     case-insensitive, so KPR_Dates_Calendars would name the module
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE ENUMS
'------------------------------------------------------------------------------
    'The function an evaluation serves
    Private Enum KPRCalendarFunction
        cfCalendars = 1                 'KPR_Dates_Calendars
        cfCalendarAliases = 2           'KPR_Dates_CalendarAliases
        cfHolidays = 3                  'KPR_Dates_Holidays
        cfHolidayName = 4               'KPR_Dates_HolidayName
    End Enum


'
'------------------------------------------------------------------------------
'
'                             WORKSHEET FUNCTIONS
'
'------------------------------------------------------------------------------
'

Public Function KPR_Dates_Calendars() As Variant

'
'------------------------------------------------------------------------------
'                         WORKSHEET FUNCTION CALENDARS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the built-in calendars: one row per code, with its description.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-16, step 1.
'
' INPUTS
'   None
'
' RETURNS
'   Variant
'     A two-dimensional array of two columns, the code and its description,
'     in the order of the data contract's codes table, NONE included; or one
'     call-level Excel error.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the host rule and returns the codes
'   table of CORE_Calendars.
'
' ERROR POLICY
'   Does not raise. HOST_UNRESOLVED is the one condition it can return.
'
' DEPENDENCIES
'   EvaluateCall. CALC-16
'
' NOTES
'   Takes no date: a workbook on the 1904 date system gets the list.
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.KPR_Dates_Calendars"

    Dim Values(1 To 1)  As Variant  'No value argument: the slot stays empty

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Evaluate the call without a value argument or a calendar
        KPR_Dates_Calendars = EvaluateCall(cfCalendars, Values, 0, Empty)

End Function

Public Function KPR_Dates_CalendarAliases() As Variant

'
'------------------------------------------------------------------------------
'                      WORKSHEET FUNCTION CALENDARALIASES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the aliases of the built-in calendars: one row per alias, with
'   the code it names.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-16, step 2.
'
' INPUTS
'   None
'
' RETURNS
'   Variant
'     A two-dimensional array of two columns, the alias and its code, in the
'     order of the codes table; or one call-level Excel error.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the host rule and returns the aliases of
'   CORE_Calendars.
'
' ERROR POLICY
'   Does not raise. HOST_UNRESOLVED is the one condition it can return.
'
' DEPENDENCIES
'   EvaluateCall. CALC-16
'
' NOTES
'   Takes no date: a workbook on the 1904 date system gets the list.
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.KPR_Dates_CalendarAliases"

    Dim Values(1 To 1)  As Variant  'No value argument: the slot stays empty

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Evaluate the call without a value argument or a calendar
        KPR_Dates_CalendarAliases = EvaluateCall(cfCalendarAliases, Values, 0, Empty)

End Function

Public Function KPR_Dates_Holidays( _
    ByVal Calendar As Variant, _
    ByVal StartDate As Variant, _
    ByVal EndDate As Variant) As Variant
'
'------------------------------------------------------------------------------
'                         WORKSHEET FUNCTION HOLIDAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Lists the holidays of a calendar from one date to another, both
'   included, with their names.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-16, steps
'   5 and 6.
'
' INPUTS
'   Calendar
'     Codes or aliases, joined with + if several, and user holiday dates with
'     an optional description beside each: a scalar, or a Range or array of
'     one or two columns, read whole for the call.
'
'   StartDate
'     The first date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD
'     text; one cell or element.
'
'   EndDate
'     The last date, read as StartDate.
'
' RETURNS
'   Variant
'     A two-dimensional array of two columns, each holiday's date and its
'     name, in ascending order; or one call-level Excel error, HOLIDAYS_NONE
'     when StartDate is after EndDate or no holiday lies between them.
'
' BEHAVIOR
'   Stores the dates unread, then runs EvaluateCall.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-16
'
' NOTES
'   - An array or a Range of several cells at StartDate or EndDate is
'     SHAPE_UNSUPPORTED: the result is one list
'   - A weekend day is listed only when it is a holiday
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.KPR_Dates_Holidays"

    Dim Values(1 To 2)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store the dates unread, then evaluate the call with the calendar
        StoreArgument Values(1), StartDate
        StoreArgument Values(2), EndDate
        KPR_Dates_Holidays = EvaluateCall(cfHolidays, Values, 2, Calendar)

End Function

Public Function KPR_Dates_HolidayName( _
    ByVal DateIn As Variant, _
    ByVal Calendar As Variant) As Variant
'
'------------------------------------------------------------------------------
'                        WORKSHEET FUNCTION HOLIDAYNAME
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of the holiday on a date under a calendar.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-16, steps
'   3 and 4.
'
' INPUTS
'   DateIn
'     A date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD text; a
'     scalar, an array or a Range.
'
'   Calendar
'     Codes or aliases, joined with + if several, and user holiday dates with
'     an optional description beside each: a scalar, or a Range or array of
'     one or two columns, read whole for the call.
'
' RETURNS
'   Variant
'     For a scalar date, a String: the holiday's name, the different names of
'     several calendars joined with "; ", a user holiday's description or
'     User holiday, or empty text on a day no calendar closes. For an array
'     or a multi-cell Range, a two-dimensional array of the argument's shape,
'     with an Excel error at each position that fails. A call-level failure
'     is one Excel error for the whole call.
'
' BEHAVIOR
'   Stores the date unread, then runs EvaluateCall.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-16
'
' NOTES
'   Takes no weekend: a holiday that falls on the weekend has its name.
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.KPR_Dates_HolidayName"

    Dim Values(1 To 1)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store the date unread, then evaluate the call with the calendar
        StoreArgument Values(1), DateIn
        KPR_Dates_HolidayName = EvaluateCall(cfHolidayName, Values, 1, Calendar)

End Function

'
'------------------------------------------------------------------------------
'
'                                  EVALUATION
'
'------------------------------------------------------------------------------
'

Private Sub StoreArgument( _
    ByRef Slot As Variant, _
    ByVal ValueIn As Variant)
'
'------------------------------------------------------------------------------
'                           STORE AN ARGUMENT UNREAD
'------------------------------------------------------------------------------
' PURPOSE
'   Stores an argument in a slot without reading it.
'
' WHY THIS EXISTS
'   A Let copy of a Variant that holds a Range reads the Range's Value. An
'   object is stored with Set, so M_Ranges receives the Range itself.
'
' INPUTS
'   Slot (ByRef, output)
'     The slot of the value arguments.
'
'   ValueIn
'     The argument as the worksheet passed it.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets an object; assigns anything else.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' STORE
'------------------------------------------------------------------------------
    'An object is stored as a reference, never through its default member
        If IsObject(ValueIn) Then
            Set Slot = ValueIn
        Else
            Slot = ValueIn
        End If

End Sub

Private Function EvaluateCall( _
    ByVal Fn As KPRCalendarFunction, _
    ByRef Values() As Variant, _
    ByVal Count As Long, _
    ByVal Calendar As Variant) As Variant
'
'------------------------------------------------------------------------------
'                               EVALUATE A CALL
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates one call of a calendar listing function: its call-level
'   stages, then its list or each position of its result.
'
' WHY THIS EXISTS
'   Every function applies the same stages in the same order, so they are
'   written once.
'
' INPUTS
'   Fn
'     The function.
'
'   Values()
'     The value arguments, in signature order, stored unread.
'
'   Count
'     How many of Values the function takes: 0, 1 or 2.
'
'   Calendar
'     The Calendar argument as the worksheet passed it; Empty for the two
'     functions that take none.
'
' RETURNS
'   Variant
'     A list, a scalar name, a two-dimensional array of names, or one
'     call-level Excel error.
'
' BEHAVIOR
'   Stage 1, the host; a function with no value argument then returns its
'   list. Stage 2, the shape of every value argument, then of Calendar;
'   stage 3, Calendar; stage 4, the capacity; stage 5, the read; then the
'   list of holidays, or the name at each position by rows, every column of
'   the first row first, against one joint calendar.
'
' ERROR POLICY
'   Does not raise. Each failing stage returns the Excel error of its
'   condition, or the error passed in. An unexpected runtime error is
'   contained as #VALUE!.
'
' DEPENDENCIES
'   M_Host, M_Ranges, CORE_Array, CORE_Err, CORE_Calendars, CJointCalendar,
'   TryResolveCalendar, ListHolidays, NameAt. Calculation contracts: Host
'   and date system, Arrays and evaluation, CALC-16
'
' NOTES
'   - A workbook on the 1904 date system refuses every function with a value
'     argument (host rule, step 3); the two lists hold no date, so only an
'     unreadable host refuses them
'   - Calendar is a setting argument: it never decides the result's shape,
'     and every failure it causes is call-level
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.EvaluateCall"

    Dim Kinds()         As KPRArgShape      'Shape kind of each value argument
    Dim RowCounts()     As Long             'Rows of each value argument
    Dim ColCounts()     As Long             'Columns of each value argument
    Dim Payloads()      As Variant          'Read payload of each value argument
    Dim CalendarKind    As KPRArgShape      'Shape kind of Calendar
    Dim CalendarRows    As Long             'Rows of Calendar
    Dim CalendarCols    As Long             'Columns of Calendar
    Dim Joint           As CJointCalendar   'The call's joint calendar
    Dim Result          As Variant          'Result of a non-scalar call
    Dim Failure         As Variant          'The error a failing stage returns
    Dim Condition       As KPRCondition     'Condition of a failing stage
    Dim I               As Long             'Argument cursor
    Dim R               As Long             'Row cursor
    Dim C               As Long             'Column cursor

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain an unexpected error as #VALUE!
        On Error GoTo Contained
    'The call's own joint calendar, dropped with the call
        Set Joint = New CJointCalendar

'------------------------------------------------------------------------------
' HOST
'------------------------------------------------------------------------------
    'Stage 1: a 1904 or unreadable worksheet host refuses the call before any
    'argument is read; a list without a value argument holds no date
        If Not M_Host.TryCheckHost(Condition) Then
            If Count > 0 Or Condition <> cdHostDate1904 Then
                EvaluateCall = CORE_Err.ErrForCondition(Condition)
                GoTo SafeExit
            End If
        End If
    'The codes table and its aliases take no argument
        If Fn = cfCalendars Then
            EvaluateCall = CORE_Calendars.CalendarList()
            GoTo SafeExit
        ElseIf Fn = cfCalendarAliases Then
            EvaluateCall = CORE_Calendars.AliasList()
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' SHAPES
'------------------------------------------------------------------------------
    'Size the per-argument arrays
        ReDim Kinds(1 To Count)
        ReDim RowCounts(1 To Count)
        ReDim ColCounts(1 To Count)
        ReDim Payloads(1 To Count)
    'Stage 2: every value argument, from its type and dimensions alone; the
    'dates of a list are one element each
        For I = 1 To Count
            If Not M_Ranges.TryDescribeArgument(Values(LBound(Values) + I - 1), _
                Kinds(I), RowCounts(I), ColCounts(I), Condition) Then
                EvaluateCall = CORE_Err.ErrForCondition(Condition)
                GoTo SafeExit
            End If
            If Fn = cfHolidays And Kinds(I) <> skScalar Then
                EvaluateCall = CORE_Err.ErrForCondition(cdShapeUnsupported)
                GoTo SafeExit
            End If
        Next I
    'Stage 2: Calendar too, before any argument is read
        If Not M_Ranges.TryDescribeArgument(Calendar, CalendarKind, _
            CalendarRows, CalendarCols, Condition) Then
            EvaluateCall = CORE_Err.ErrForCondition(Condition)
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' SETTINGS
'------------------------------------------------------------------------------
    'Stage 3: Calendar, read whole for the call
        If Not TryResolveCalendar(Calendar, CalendarKind, CalendarRows, _
            CalendarCols, Joint, Failure) Then
            EvaluateCall = Failure
            GoTo SafeExit
        End If
    'Stage 4: the capacity of the names, from the dimensions alone; a list
    'is checked once its rows are known
        If Fn = cfHolidayName Then
            If Not CORE_Array.CheckCapacity(RowCounts(1), ColCounts(1), _
                Condition) Then
                EvaluateCall = CORE_Err.ErrForCondition(Condition)
                GoTo SafeExit
            End If
        End If

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Stage 5: only now is any value argument read
        For I = 1 To Count
            If Not M_Ranges.TryReadArgument(Values(LBound(Values) + I - 1), _
                Payloads(I), Kinds(I), RowCounts(I), ColCounts(I), _
                Condition) Then
                EvaluateCall = CORE_Err.ErrForCondition(Condition)
                GoTo SafeExit
            End If
        Next I

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'The holidays between two dates are one list
        If Fn = cfHolidays Then
            EvaluateCall = ListHolidays(Payloads(1), Payloads(2), Joint)
            GoTo SafeExit
        End If
    'A scalar date has one name
        If Kinds(1) = skScalar Then
            EvaluateCall = NameAt(Payloads(1), Joint)
            GoTo SafeExit
        End If
    'Any other date argument gives an array of its shape, evaluated by rows
        If Not CORE_Array.TryAllocateOutput(RowCounts(1), ColCounts(1), Result, _
            Condition) Then
            EvaluateCall = CORE_Err.ErrForCondition(Condition)
            GoTo SafeExit
        End If
        For R = 1 To RowCounts(1)
            For C = 1 To ColCounts(1)
                Result(R, C) = NameAt(CORE_Array.ElementAt(Payloads(1), Kinds(1), _
                    R, C), Joint)
            Next C
        Next R
        EvaluateCall = Result

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Drop the call's joint calendar
        Set Joint = Nothing
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Contained:
    'A defect, contained as #VALUE! (data contract, Internal failures)
        EvaluateCall = CORE_Err.ErrValue() ' Error discarded by design: style-ignore: ErrorCapture
        Set Joint = Nothing

End Function

Private Function TryResolveCalendar( _
    ByVal CalendarIn As Variant, _
    ByVal Kind As KPRArgShape, _
    ByVal RowCount As Long, _
    ByVal ColCount As Long, _
    ByVal Joint As CJointCalendar, _
    ByRef Failure As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                          READ THE CALENDAR SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the Calendar argument, whole, into the call's joint calendar.
'
' WHY THIS EXISTS
'   Calendar is a setting argument: every failure it causes is call-level,
'   and its list is checked for capacity before any cell of it is read
'   (DATA_CONTRACT.md, Calendar argument).
'
' INPUTS
'   CalendarIn
'     The argument as the worksheet passed it.
'
'   Kind, RowCount, ColCount
'     Its shape, as M_Ranges.TryDescribeArgument returned it.
'
'   Joint
'     The call's joint calendar, filled on success.
'
'   Failure (ByRef, output)
'     Assigned on failure: the call-level Excel error.
'
' RETURNS
'   Boolean
'     True when the calendar was read; False with Failure.
'
' BEHAVIOR
'   Rejects a list of 100,001 cells or more (CAPACITY_EXCEEDED), reads the
'   argument through M_Ranges, then lets CORE_BusinessDays.TryReadCalendar
'   read each row. An error passed in is returned unchanged.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CORE_Array.CheckCapacity, M_Ranges.TryReadArgument,
'   CORE_BusinessDays.TryReadCalendar, CORE_Err.ErrForCondition
'
' NOTES
'   The same reading as KPR_DATES_BUSINESS_DAYS, so that a calendar means the
'   same in every function
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.TryResolveCalendar"

    Dim Payload         As Variant      'The argument as read
    Dim PassedError     As Variant      'An error passed in the list
    Dim Condition       As KPRCondition 'Condition of a rejected calendar

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Default outcome is failure
        TryResolveCalendar = False
    'The list's capacity, from its dimensions alone
        If Not CORE_Array.CheckCapacity(RowCount, ColCount, Condition) Then
            Failure = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
    'Only now is the list read
        If Not M_Ranges.TryReadArgument(CalendarIn, Payload, Kind, RowCount, _
            ColCount, Condition) Then
            Failure = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
    'Each row, by the calendar argument's rules
        If Not CORE_BusinessDays.TryReadCalendar(Payload, Kind, RowCount, _
            ColCount, Joint, PassedError, Condition) Then
            If Condition = cdCalendarErrorPropagated Then
                Failure = PassedError
            Else
                Failure = CORE_Err.ErrForCondition(Condition)
            End If
            Exit Function
        End If
        TryResolveCalendar = True

End Function

Private Function ListHolidays( _
    ByVal StartValue As Variant, _
    ByVal EndValue As Variant, _
    ByVal Joint As CJointCalendar) As Variant
'
'------------------------------------------------------------------------------
'                      LIST THE HOLIDAYS OF THE CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Lists the holidays of the call's calendar from one date to the other,
'   with their names.
'
' WHY THIS EXISTS
'   KPR_Dates_Holidays returns one list, not a value per position.
'
' INPUTS
'   StartValue
'     StartDate, as read.
'
'   EndValue
'     EndDate, as read.
'
'   Joint
'     The call's joint calendar.
'
' RETURNS
'   Variant
'     A two-dimensional array (1 To rows, 1 To 2): each date, then its name;
'     or one Excel error.
'
' BEHAVIOR
'   Reads StartDate, then EndDate, then lets CORE_BusinessDays.TryListHolidays
'   judge the coverage of both, an empty or reversed range and the capacity,
'   and copies the list.
'
' ERROR POLICY
'   Does not raise. The first date that fails decides the error, and an error
'   passed in is returned unchanged.
'
' DEPENDENCIES
'   TryElementDate, CORE_BusinessDays.TryListHolidays,
'   CORE_Array.TryAllocateOutput, CORE_Err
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
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.ListHolidays"

    Dim StartDate       As Date         'The first date
    Dim EndDate         As Date         'The last date
    Dim Dates()         As Date         'The holidays
    Dim NameList()      As String       'Their names
    Dim RowCount        As Long         'Holidays listed
    Dim Result          As Variant      'The list
    Dim Failure         As Variant      'The error of a rejected date
    Dim Condition       As KPRCondition 'Condition of a refused list
    Dim RowIndex        As Long         'Row copied

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Each date, in signature order
        If Not TryElementDate(StartValue, StartDate, Failure) Then
            ListHolidays = Failure
            Exit Function
        End If
        If Not TryElementDate(EndValue, EndDate, Failure) Then
            ListHolidays = Failure
            Exit Function
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The holidays between them, or the condition that refuses the list
        If Not CORE_BusinessDays.TryListHolidays(Joint, StartDate, EndDate, _
            Dates, NameList, RowCount, Condition) Then
            ListHolidays = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
    'Each holiday's date, then its name
        If Not CORE_Array.TryAllocateOutput(RowCount, 2, Result, Condition) Then
            ListHolidays = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
        For RowIndex = 1 To RowCount
            Result(RowIndex, 1) = Dates(RowIndex)
            Result(RowIndex, 2) = NameList(RowIndex)
        Next RowIndex
        ListHolidays = Result

End Function

Private Function NameAt( _
    ByVal ValueIn As Variant, _
    ByVal Joint As CJointCalendar) As Variant
'
'------------------------------------------------------------------------------
'                        NAME THE HOLIDAY AT A POSITION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the holiday name of one element of the date argument.
'
' WHY THIS EXISTS
'   KPR_Dates_HolidayName evaluates each position on its own, so that a date
'   that fails gives an error at its position only.
'
' INPUTS
'   ValueIn
'     The element.
'
'   Joint
'     The call's joint calendar.
'
' RETURNS
'   Variant
'     The name as a String, possibly empty; or the element's Excel error.
'
' BEHAVIOR
'   Reads the date, then lets CORE_BusinessDays.TryHolidayName judge its
'   coverage and name it.
'
' ERROR POLICY
'   Does not raise. An unexpected runtime error is contained as #VALUE!.
'
' DEPENDENCIES
'   TryElementDate, CORE_BusinessDays.TryHolidayName, CORE_Err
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
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.NameAt"

    Dim DateIn          As Date         'The date
    Dim HolidayText     As String       'Its name
    Dim Failure         As Variant      'The error of a rejected date
    Dim Condition       As KPRCondition 'Condition of a refused date

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain an unexpected error as #VALUE!
        On Error GoTo Contained

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The date, then its name or the condition that refuses it
        If Not TryElementDate(ValueIn, DateIn, Failure) Then
            NameAt = Failure
        ElseIf CORE_BusinessDays.TryHolidayName(Joint, DateIn, HolidayText, _
            Condition) Then
            NameAt = HolidayText
        Else
            NameAt = CORE_Err.ErrForCondition(Condition)
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Done
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Contained:
    'A defect, contained as #VALUE! (data contract, Internal failures)
        NameAt = CORE_Err.ErrValue() ' Error discarded by design: style-ignore: ErrorCapture

End Function

Private Function TryElementDate( _
    ByVal ValueIn As Variant, _
    ByRef DateOut As Date, _
    ByRef Failure As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                          READ A DATE AT A POSITION
'------------------------------------------------------------------------------
' PURPOSE
'   Reads one element of a date argument.
'
' WHY THIS EXISTS
'   Each position reads its dates by the data contract's Date values, and an
'   error passed in is returned unchanged.
'
' INPUTS
'   ValueIn
'     The element.
'
'   DateOut (ByRef, output)
'     Assigned on success: the date, its time removed.
'
'   Failure (ByRef, output)
'     Assigned on failure: the element's Excel error.
'
' RETURNS
'   Boolean
'     True with the date; False with Failure.
'
' BEHAVIOR
'   Unwraps the scalar, returns an error passed in, then parses the date.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CORE_Array.TryUnwrapScalar, CORE_Parse.TryParseDateScalar, CORE_Err
'
' NOTES
'   An element that is itself an array is SHAPE_UNSUPPORTED.
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_CALENDAR_LISTS.TryElementDate"

    Dim ScalarOut       As Variant      'The element's single value
    Dim Condition       As KPRCondition 'Condition of a rejected value

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Default outcome is failure
        TryElementDate = False
    'Isolate the scalar; a payload element is always one
        If Not CORE_Array.TryUnwrapScalar(ValueIn, ScalarOut) Then
            Failure = CORE_Err.ErrForCondition(cdShapeUnsupported)
            Exit Function
        End If
    'An error passed in is returned unchanged (INPUT_ERROR_PROPAGATED)
        If VarType(ScalarOut) = vbError Then
            Failure = ScalarOut
            Exit Function
        End If
    'Parse the date under the data contract's Date values
        If Not CORE_Parse.TryParseDateScalar(ScalarOut, DateOut, _
            Condition) Then
            Failure = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
        TryElementDate = True

End Function
