Attribute VB_Name = "KPR_DATES_BUSINESS_DAYS"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: KPR_DATES_BUSINESS_DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   The business-day worksheet functions: weekend, holiday and business-day
'   tests, business-day shifts, business days between two dates and the
'   roll of a date by a business day convention.
'
' WHY THIS EXISTS
'   A worksheet calls these functions by name. Each one checks the calling
'   workbook, reads its arguments in the order and with the rules of the
'   calculation contracts, and returns its result or an Excel error, cell
'   for cell. No calendar algorithm lives here: CORE_BusinessDays and
'   CJointCalendar compute, CORE_Parse reads values, CORE_Array and M_Ranges
'   handle shapes, and M_Host reads the host.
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
'   and evaluation, with the setting rule of the Business-day contracts:
'     1. the host rule (M_Host.TryCheckHost);
'     2. the shape of every value argument, then of Calendar, from type and
'        dimensions alone;
'     3. Convention, then Calendar, each read whole for the call, then
'        Opt_Weekend, then the resolved shape (SHAPE_MISMATCH);
'     4. the capacity, from the dimensions alone;
'     5. the read of every value argument;
'     6. the elements, by rows, through EvaluateElement.
'
' ERROR POLICY
'   No function raises to the worksheet. Every rejection is an Excel error
'   built by CORE_Err.ErrForCondition, or an error passed in, returned
'   unchanged. A runtime error that a contract-conforming call cannot cause
'   is contained as #VALUE!: reaching it is a defect.
'
' DEPENDENCIES
'   CORE_BusinessDays, CJointCalendar, CORE_Err, CORE_Parse, CORE_Array,
'   M_Ranges, M_Host. Calculation contracts:
'   docs/methodology/CALCULATION_CONTRACTS.md, CALC-11 to CALC-15 and the
'   common rules; data contract: docs/methodology/DATA_CONTRACT.md, Calendar
'   arguments and Convention argument
'
' NOTES
'   - The public functions are exactly the six names of
'     docs/PUBLIC_API.txt for this module, [supported]. Every other member is
'     Private
'   - No function is volatile: a calendar's holidays are fixed by its rules
'   - The facade never reads a Range: it passes every argument to M_Ranges
'     unread
'   - The joint calendar belongs to one call and is dropped with it, so the
'     holidays of a year are built at most once per call
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE ENUMS
'------------------------------------------------------------------------------
    'The function an evaluation serves
    Private Enum KPRBusinessFunction
        bfIsWeekend = 1                 'KPR_Dates_IsWeekend
        bfIsHoliday = 2                 'KPR_Dates_IsHoliday
        bfIsBusinessDay = 3             'KPR_Dates_IsBusinessDay
        bfAddBusinessDays = 4           'KPR_Dates_AddBusinessDays
        bfBusinessDaysBetween = 5       'KPR_Dates_BusinessDaysBetween
        bfRollDate = 6                  'KPR_Dates_RollDate
    End Enum


'
'------------------------------------------------------------------------------
'
'                             WORKSHEET FUNCTIONS
'
'------------------------------------------------------------------------------
'

Public Function KPR_Dates_IsWeekend( _
    ByVal DateIn As Variant, _
    Optional ByVal Opt_Weekend As Variant = 1) As Variant
'
'------------------------------------------------------------------------------
'                         WORKSHEET FUNCTION ISWEEKEND
'------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a date falls on a closed weekday of the weekend.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-12.
'
' INPUTS
'   DateIn
'     A date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD text; a
'     scalar, an array or a Range.
'
'   Opt_Weekend
'     The weekend, with the convention of WORKDAY.INTL: 1 to 7, 11 to 17, or
'     seven characters 0 or 1, Monday first; one cell or element at most,
'     default 1, Saturday and Sunday.
'
' RETURNS
'   Variant
'     For a scalar date, a Boolean. For an array or a multi-cell Range, a
'     two-dimensional array of the argument's shape, with an Excel error at
'     each position that fails. A call-level failure is one Excel error for
'     the whole call.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the stages of the calculation contracts
'   and evaluates each position.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-12
'
' NOTES
'   Takes no calendar, so no coverage applies.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.KPR_Dates_IsWeekend"

    Dim Values(1 To 1)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store the date unread, then evaluate the call without a calendar
        StoreArgument Values(1), DateIn
        KPR_Dates_IsWeekend = EvaluateCall(bfIsWeekend, Values, Empty, _
            Empty, Opt_Weekend)

End Function

Public Function KPR_Dates_IsHoliday( _
    ByVal DateIn As Variant, _
    ByVal Calendar As Variant) As Variant
'
'------------------------------------------------------------------------------
'                         WORKSHEET FUNCTION ISHOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a date is a holiday of a calendar.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-11.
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
'     For a scalar date, a Boolean. For an array or a multi-cell Range, a
'     two-dimensional array of the argument's shape, with an Excel error at
'     each position that fails. A call-level failure is one Excel error for
'     the whole call.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the stages of the calculation contracts
'   and evaluates each position.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-11
'
' NOTES
'   Takes no weekend: a holiday that falls on the weekend is a holiday.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.KPR_Dates_IsHoliday"

    Dim Values(1 To 1)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store the date unread, then evaluate the call with the default weekend
        StoreArgument Values(1), DateIn
        KPR_Dates_IsHoliday = EvaluateCall(bfIsHoliday, Values, Empty, _
            Calendar, Empty)

End Function

Public Function KPR_Dates_IsBusinessDay( _
    ByVal DateIn As Variant, _
    ByVal Calendar As Variant, _
    Optional ByVal Opt_Weekend As Variant = 1) As Variant
'
'------------------------------------------------------------------------------
'                       WORKSHEET FUNCTION ISBUSINESSDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a date is a business day: neither on the weekend nor a
'   holiday of the calendar.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-12.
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
'   Opt_Weekend
'     The weekend, with the convention of WORKDAY.INTL: 1 to 7, 11 to 17, or
'     seven characters 0 or 1, Monday first; one cell or element at most,
'     default 1, Saturday and Sunday.
'
' RETURNS
'   Variant
'     For a scalar date, a Boolean. For an array or a multi-cell Range, a
'     two-dimensional array of the argument's shape, with an Excel error at
'     each position that fails. A call-level failure is one Excel error for
'     the whole call.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the stages of the calculation contracts
'   and evaluates each position.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-12
'
' NOTES
'   A date outside a built-in calendar's coverage is #N/A even on the
'   weekend: which inputs are refused never depends on the answer.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.KPR_Dates_IsBusinessDay"

    Dim Values(1 To 1)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store the date unread, then evaluate the call
        StoreArgument Values(1), DateIn
        KPR_Dates_IsBusinessDay = EvaluateCall(bfIsBusinessDay, Values, _
            Empty, Calendar, Opt_Weekend)

End Function

Public Function KPR_Dates_AddBusinessDays( _
    ByVal DateIn As Variant, _
    ByVal nDays As Variant, _
    ByVal Calendar As Variant, _
    Optional ByVal Opt_Weekend As Variant = 1) As Variant
'
'------------------------------------------------------------------------------
'                      WORKSHEET FUNCTION ADDBUSINESSDAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the date a signed number of business days away.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-13.
'
' INPUTS
'   DateIn
'     A date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD text; a
'     scalar, an array or a Range.
'
'   nDays
'     A signed whole number of business days; a scalar, an array or a Range.
'
'   Calendar
'     Codes or aliases, joined with + if several, and user holiday dates with
'     an optional description beside each: a scalar, or a Range or array of
'     one or two columns, read whole for the call.
'
'   Opt_Weekend
'     The weekend, with the convention of WORKDAY.INTL: 1 to 7, 11 to 17, or
'     seven characters 0 or 1, Monday first; one cell or element at most,
'     default 1, Saturday and Sunday.
'
' RETURNS
'   Variant
'     For scalar arguments, a Date; #NUM! when the walk leaves the window,
'     #N/A when it leaves a built-in calendar's coverage. For an array or a
'     multi-cell Range, a two-dimensional array of the arguments' shape, with
'     an Excel error at each position that fails. A call-level failure is one
'     Excel error for the whole call.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the stages of the calculation contracts
'   and evaluates each position in signature order.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-13
'
' NOTES
'   DateIn itself is never counted, and a shift of zero returns it
'   unchanged, as WORKDAY.INTL does.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.KPR_Dates_AddBusinessDays"

    Dim Values(1 To 2)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store each value argument unread, then evaluate the call
        StoreArgument Values(1), DateIn
        StoreArgument Values(2), nDays
        KPR_Dates_AddBusinessDays = EvaluateCall(bfAddBusinessDays, Values, _
            Empty, Calendar, Opt_Weekend)

End Function

Public Function KPR_Dates_BusinessDaysBetween( _
    ByVal StartDate As Variant, _
    ByVal EndDate As Variant, _
    ByVal Calendar As Variant, _
    Optional ByVal Opt_Weekend As Variant = 1) As Variant
'
'------------------------------------------------------------------------------
'                    WORKSHEET FUNCTION BUSINESSDAYSBETWEEN
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the signed number of business days from one date to another.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-14.
'
' INPUTS
'   StartDate
'     A date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD text; a
'     scalar, an array or a Range.
'
'   EndDate
'     A date, read as StartDate.
'
'   Calendar
'     Codes or aliases, joined with + if several, and user holiday dates with
'     an optional description beside each: a scalar, or a Range or array of
'     one or two columns, read whole for the call.
'
'   Opt_Weekend
'     The weekend, with the convention of WORKDAY.INTL: 1 to 7, 11 to 17, or
'     seven characters 0 or 1, Monday first; one cell or element at most,
'     default 1, Saturday and Sunday.
'
' RETURNS
'   Variant
'     For scalar arguments, a Long: the business days after StartDate up to
'     and including EndDate, negative when EndDate comes first. For an array
'     or a multi-cell Range, a two-dimensional array of the arguments' shape,
'     with an Excel error at each position that fails. A call-level failure
'     is one Excel error for the whole call.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the stages of the calculation contracts
'   and evaluates each position in signature order.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-14
'
' NOTES
'   Unlike NETWORKDAYS.INTL, the start is not counted, so that
'   AddBusinessDays(StartDate, BusinessDaysBetween(StartDate, EndDate)) is
'   EndDate when EndDate is a business day.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.KPR_Dates_BusinessDaysBetween"

    Dim Values(1 To 2)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store each value argument unread, then evaluate the call
        StoreArgument Values(1), StartDate
        StoreArgument Values(2), EndDate
        KPR_Dates_BusinessDaysBetween = EvaluateCall(bfBusinessDaysBetween, _
            Values, Empty, Calendar, Opt_Weekend)

End Function

Public Function KPR_Dates_RollDate( _
    ByVal DateIn As Variant, _
    ByVal Convention As Variant, _
    ByVal Calendar As Variant, _
    Optional ByVal Opt_Weekend As Variant = 1) As Variant
'
'------------------------------------------------------------------------------
'                         WORKSHEET FUNCTION ROLLDATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a date moved to a business day by a business day convention.
'
' WHY THIS EXISTS
'   The supported worksheet function of calculation contract CALC-15.
'
' INPUTS
'   DateIn
'     A date: a VBA Date, a 1900-system serial or exact YYYY-MM-DD text; a
'     scalar, an array or a Range.
'
'   Convention
'     FOLLOWING, MODFOLLOWING, PRECEDING, MODPRECEDING or NONE, or one of
'     their aliases, without letter case: one cell or element, read for the
'     whole call.
'
'   Calendar
'     Codes or aliases, joined with + if several, and user holiday dates with
'     an optional description beside each: a scalar, or a Range or array of
'     one or two columns, read whole for the call.
'
'   Opt_Weekend
'     The weekend, with the convention of WORKDAY.INTL: 1 to 7, 11 to 17, or
'     seven characters 0 or 1, Monday first; one cell or element at most,
'     default 1, Saturday and Sunday.
'
' RETURNS
'   Variant
'     For scalar arguments, a Date: DateIn when it is a business day or the
'     convention is NONE, otherwise the business day the convention finds;
'     #NUM! when the walk leaves the window, #N/A when it leaves a built-in
'     calendar's coverage. For an array or a multi-cell Range, a
'     two-dimensional array of the arguments' shape, with an Excel error at
'     each position that fails. A call-level failure is one Excel error for
'     the whole call.
'
' BEHAVIOR
'   Runs EvaluateCall, which applies the stages of the calculation contracts
'   and evaluates each position in signature order.
'
' ERROR POLICY
'   Does not raise. Each condition returns the error of the data contract's
'   Conditions table, and an error passed in is returned unchanged.
'
' DEPENDENCIES
'   StoreArgument, EvaluateCall. CALC-15
'
' NOTES
'   MODFOLLOWING walks forward only when the month holds a business day
'   after DateIn, and MODPRECEDING back only when it holds one before it
'   (CALC-15, step 8).
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.KPR_Dates_RollDate"

    Dim Values(1 To 1)  As Variant  'Value arguments, in signature order

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Store the value argument unread, then evaluate the call
        StoreArgument Values(1), DateIn
        KPR_Dates_RollDate = EvaluateCall(bfRollDate, Values, Convention, _
            Calendar, Opt_Weekend)

End Function

'
'------------------------------------------------------------------------------
'
'                                 CALL ENGINE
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
'   2026-12-17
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
    ByVal Fn As KPRBusinessFunction, _
    ByRef Values() As Variant, _
    ByVal ConventionIn As Variant, _
    ByVal Calendar As Variant, _
    ByVal Weekend As Variant) As Variant
'
'------------------------------------------------------------------------------
'                               EVALUATE A CALL
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates one call of a business-day function: its call-level stages,
'   then each position of the result.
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
'   ConventionIn
'     The Convention argument as the worksheet passed it; read only by
'     KPR_Dates_RollDate, Empty for the other functions.
'
'   Calendar
'     The Calendar argument as the worksheet passed it; ignored by
'     KPR_Dates_IsWeekend.
'
'   Weekend
'     The Opt_Weekend argument as the worksheet passed it; Empty, the
'     default, for KPR_Dates_IsHoliday.
'
' RETURNS
'   Variant
'     A scalar result, a two-dimensional array of results, or one call-level
'     Excel error.
'
' BEHAVIOR
'   Stage 1, the host; stage 2, the shape of every value argument, then of
'   Calendar; stage 3, Convention, then Calendar, then Opt_Weekend, then the
'   resolved shape;
'   stage 4, the capacity; stage 5, the read; then each position by rows,
'   every column of the first row first, against one joint calendar.
'
' ERROR POLICY
'   Does not raise. Each failing stage returns the Excel error of its
'   condition, or the error passed in. An unexpected runtime error is
'   contained as #VALUE!.
'
' DEPENDENCIES
'   M_Host, M_Ranges, CORE_Array, CORE_Err, CJointCalendar,
'   TryResolveConvention, TryResolveCalendar, TryResolveWeekend,
'   EvaluateElement. Calculation
'   contracts: Arrays and evaluation, Business-day contracts
'
' NOTES
'   - Convention and Calendar are setting arguments: they never decide the
'     result's shape, and they are read at stage 3, before the controls, in
'     signature order, so that every failure they cause is call-level
'   - KPR_Dates_IsWeekend builds a joint calendar with the weekend only
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.EvaluateCall"

    Dim Count           As Long              'Number of value arguments
    Dim Kinds()         As KPRArgShape       'Shape kind of each value argument
    Dim RowCounts()     As Long              'Rows of each value argument
    Dim ColCounts()     As Long              'Columns of each value argument
    Dim Payloads()      As Variant           'Read payload of each value argument
    Dim Elements()      As Variant           'Each argument's value at a position
    Dim CalendarKind    As KPRArgShape       'Shape kind of Calendar
    Dim CalendarRows    As Long              'Rows of Calendar
    Dim CalendarCols    As Long              'Columns of Calendar
    Dim Joint           As CJointCalendar    'The call's joint calendar
    Dim Rule            As KPRRollConvention 'The call's roll convention
    Dim OutKind         As KPRArgShape       'Resolved shape kind
    Dim OutRows         As Long              'Resolved rows
    Dim OutCols         As Long              'Resolved columns
    Dim Result          As Variant           'Result of a non-scalar call
    Dim Failure         As Variant           'The error a failing stage returns
    Dim Condition       As KPRCondition      'Condition of a failing stage
    Dim I               As Long              'Argument cursor
    Dim R               As Long              'Row cursor
    Dim C               As Long              'Column cursor

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain an unexpected error as #VALUE!
        On Error GoTo Contained
    'Size the per-argument arrays
        Count = UBound(Values) - LBound(Values) + 1
        ReDim Kinds(1 To Count)
        ReDim RowCounts(1 To Count)
        ReDim ColCounts(1 To Count)
        ReDim Payloads(1 To Count)
        ReDim Elements(1 To Count)
    'The call's own joint calendar, dropped with the call
        Set Joint = New CJointCalendar

'------------------------------------------------------------------------------
' CHECK HOST
'------------------------------------------------------------------------------
    'Stage 1: a 1904 or unreadable worksheet host refuses the call before any
    'argument is read
        If Not M_Host.TryCheckHost(Condition) Then
            EvaluateCall = CORE_Err.ErrForCondition(Condition)
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' CLASSIFY SHAPES
'------------------------------------------------------------------------------
    'Stage 2: every value argument, from its type and dimensions alone
        For I = 1 To Count
            If Not M_Ranges.TryDescribeArgument(Values(LBound(Values) + I - 1), _
                Kinds(I), RowCounts(I), ColCounts(I), Condition) Then
                EvaluateCall = CORE_Err.ErrForCondition(Condition)
                GoTo SafeExit
            End If
        Next I
    'Stage 2: Calendar too, before any argument is read
        If Fn <> bfIsWeekend Then
            If Not M_Ranges.TryDescribeArgument(Calendar, CalendarKind, _
                CalendarRows, CalendarCols, Condition) Then
                EvaluateCall = CORE_Err.ErrForCondition(Condition)
                GoTo SafeExit
            End If
        End If

'------------------------------------------------------------------------------
' RESOLVE SETTINGS
'------------------------------------------------------------------------------
    'Stage 3: Convention, one cell or element, read for the whole call
        If Fn = bfRollDate Then
            If Not TryResolveConvention(ConventionIn, Rule, Failure) Then
                EvaluateCall = Failure
                GoTo SafeExit
            End If
        End If
    'Stage 3: Calendar, read whole for the call
        If Fn <> bfIsWeekend Then
            If Not TryResolveCalendar(Calendar, CalendarKind, CalendarRows, _
                CalendarCols, Joint, Failure) Then
                EvaluateCall = Failure
                GoTo SafeExit
            End If
        End If
    'Stage 3: Opt_Weekend, one element at most
        If Not TryResolveWeekend(Weekend, Joint, Failure) Then
            EvaluateCall = Failure
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' RESOLVE SHAPE
'------------------------------------------------------------------------------
    'Stage 3: a scalar repeats over the arrays, which must all have one shape
        OutKind = skScalar
        OutRows = 1
        OutCols = 1
        For I = 1 To Count
            If Not CORE_Array.AccumulateShape(OutKind, OutRows, OutCols, _
                Kinds(I), RowCounts(I), ColCounts(I), Condition) Then
                EvaluateCall = CORE_Err.ErrForCondition(Condition)
                GoTo SafeExit
            End If
        Next I
    'Stage 4: the capacity, from the dimensions alone
        If Not CORE_Array.CheckCapacity(OutRows, OutCols, Condition) Then
            EvaluateCall = CORE_Err.ErrForCondition(Condition)
            GoTo SafeExit
        End If

'------------------------------------------------------------------------------
' READ ARGUMENTS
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
    'An all-scalar call returns a scalar
        If OutKind = skScalar Then
            For I = 1 To Count
                Elements(I) = Payloads(I)
            Next I
            EvaluateCall = EvaluateElement(Fn, Elements, Joint, Rule)
            GoTo SafeExit
        End If
    'Any other call returns a two-dimensional array, evaluated by rows
        If Not CORE_Array.TryAllocateOutput(OutRows, OutCols, Result, _
            Condition) Then
            EvaluateCall = CORE_Err.ErrForCondition(Condition)
            GoTo SafeExit
        End If
        For R = 1 To OutRows
            For C = 1 To OutCols
                For I = 1 To Count
                    Elements(I) = CORE_Array.ElementAt(Payloads(I), Kinds(I), _
                        R, C)
                Next I
                Result(R, C) = EvaluateElement(Fn, Elements, Joint, Rule)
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

Private Function TryResolveConvention( _
    ByVal ConventionIn As Variant, _
    ByRef Convention As KPRRollConvention, _
    ByRef Failure As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                         READ THE CONVENTION SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the Convention argument, one cell or element, for the whole call.
'
' WHY THIS EXISTS
'   Convention is a setting argument: a scalar whose every failure is
'   call-level, with the conditions of the data contract's Convention
'   argument.
'
' INPUTS
'   ConventionIn
'     The argument as the worksheet passed it.
'
'   Convention (ByRef, output)
'     Assigned on success: the convention named.
'
'   Failure (ByRef, output)
'     Assigned on failure: the call-level Excel error.
'
' RETURNS
'   Boolean
'     True with the convention; False with Failure.
'
' BEHAVIOR
'   An omitted argument is SETTING_BLANK. Reads the single element through
'   M_Ranges, where more than one cell or element is SETTING_NOT_SCALAR, then
'   parses it with CORE_BusinessDays. An error passed in is returned
'   unchanged.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   M_Ranges.TryReadControl, CORE_BusinessDays.TryParseConvention,
'   CORE_Err.ErrForCondition
'
' NOTES
'   Missing is tested first: VBA passes it as an error value, which must not
'   be returned as an error passed in.
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.TryResolveConvention"

    Dim ScalarOut       As Variant      'The setting's single element
    Dim Condition       As KPRCondition 'Condition of a rejected setting

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Default outcome is failure
        TryResolveConvention = False
    'An omitted setting names no convention
        If IsMissing(ConventionIn) Then
            Failure = CORE_Err.ErrForCondition(cdSettingBlank)
            Exit Function
        End If
    'One cell or element; a larger setting is not a scalar
        If Not M_Ranges.TryReadControl(ConventionIn, ScalarOut, _
            Condition) Then
            If Condition = cdControlNotScalar Then
                Condition = cdSettingNotScalar
            End If
            Failure = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
    'Parse the convention; an error passed in is returned unchanged
        If Not CORE_BusinessDays.TryParseConvention(ScalarOut, Convention, _
            Condition) Then
            If Condition = cdConventionErrorPropagated Then
                Failure = ScalarOut
            Else
                Failure = CORE_Err.ErrForCondition(Condition)
            End If
            Exit Function
        End If
        TryResolveConvention = True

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
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.TryResolveCalendar"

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

Private Function TryResolveWeekend( _
    ByVal WeekendIn As Variant, _
    ByVal Joint As CJointCalendar, _
    ByRef Failure As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                           READ THE WEEKEND CONTROL
'------------------------------------------------------------------------------
' PURPOSE
'   Reads Opt_Weekend and sets it on the call's joint calendar.
'
' WHY THIS EXISTS
'   Opt_Weekend is a control: one cell or element at most, and every failure
'   is call-level (DATA_CONTRACT.md, Weekend argument).
'
' INPUTS
'   WeekendIn
'     The control as the worksheet passed it; Missing or Empty for the
'     default.
'
'   Joint
'     The call's joint calendar, whose weekend is set on success.
'
'   Failure (ByRef, output)
'     Assigned on failure: the call-level Excel error.
'
' RETURNS
'   Boolean
'     True when the weekend was set; False with Failure.
'
' BEHAVIOR
'   Reads the single element through M_Ranges, returns an error passed in
'   unchanged, then parses the weekend with CORE_BusinessDays.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   M_Ranges.TryReadControl, CORE_BusinessDays.TryParseWeekend,
'   CJointCalendar.SetWeekend, CORE_Err.ErrForCondition
'
' NOTES
'   Missing reads as Empty, so the default comes from one place.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.TryResolveWeekend"

    Dim ScalarOut       As Variant      'The control's single element
    Dim Closed()        As Boolean      'The closed weekdays
    Dim Condition       As KPRCondition 'Condition of a rejected control

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Default outcome is failure
        TryResolveWeekend = False
    'A control forwarded as Missing takes the default
        If IsMissing(WeekendIn) Then
            ScalarOut = Empty
        ElseIf Not M_Ranges.TryReadControl(WeekendIn, ScalarOut, _
            Condition) Then
            Failure = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
    'An error passed as the control is returned unchanged for the whole call
        If VarType(ScalarOut) = vbError Then
            Failure = ScalarOut
            Exit Function
        End If
    'Parse the weekend and set it
        If Not CORE_BusinessDays.TryParseWeekend(ScalarOut, Closed, _
            Condition) Then
            Failure = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
        Joint.SetWeekend Closed
        TryResolveWeekend = True

End Function

'
'------------------------------------------------------------------------------
'
'                                  ELEMENTS
'
'------------------------------------------------------------------------------
'

Private Function EvaluateElement( _
    ByVal Fn As KPRBusinessFunction, _
    ByRef Elements() As Variant, _
    ByVal Joint As CJointCalendar, _
    ByVal Rule As KPRRollConvention) As Variant
'
'------------------------------------------------------------------------------
'                            EVALUATE ONE POSITION
'------------------------------------------------------------------------------
' PURPOSE
'   Evaluates one position of a call: reads its value arguments in signature
'   order and applies the function's rule.
'
' WHY THIS EXISTS
'   A failed element never stops its neighbours, so each position returns
'   its own value or Excel error.
'
' INPUTS
'   Fn
'     The function.
'
'   Elements()
'     The value of each value argument at this position, in signature order.
'
'   Joint
'     The call's joint calendar, its weekend set.
'
'   Rule
'     The call's roll convention; read only by KPR_Dates_RollDate.
'
' RETURNS
'   Variant
'     The result: a Boolean, a Date or a Long; or the Excel error of the
'     first argument that fails, or of the rule that rejects the element.
'
' BEHAVIOR
'   Reads each value argument in signature order; the first that fails
'   decides the element. Then calls the core rule, which refuses a date
'   outside a built-in calendar's coverage and a walk that leaves the window
'   or the coverage.
'
' ERROR POLICY
'   Does not raise. An unexpected runtime error is contained as #VALUE!.
'
' DEPENDENCIES
'   TryElementDate, TryElementLong, CORE_BusinessDays, CJointCalendar,
'   CORE_Err
'
' NOTES
'   None
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.EvaluateElement"

    Dim D1              As Date         'First date argument
    Dim D2              As Date         'Second date argument
    Dim Shift           As Long         'Business days to shift by
    Dim Flag            As Boolean      'A test's result
    Dim Shifted         As Date         'A shifted date
    Dim Counted         As Long         'A count of business days
    Dim Failure         As Variant      'The error of the first failing value
    Dim Condition       As KPRCondition 'Condition of a failing rule

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain an unexpected error as #VALUE!
        On Error GoTo Contained

'------------------------------------------------------------------------------
' EVALUATE
'------------------------------------------------------------------------------
    'Read the arguments in signature order; the first that fails decides the
    'element
        Select Case Fn
            Case bfIsWeekend
                If Not TryElementDate(Elements(1), D1, Failure) Then GoTo Failed
                EvaluateElement = Joint.IsWeekend(D1)
            Case bfIsHoliday
                If Not TryElementDate(Elements(1), D1, Failure) Then GoTo Failed
                If Not CORE_BusinessDays.TryIsHoliday(Joint, D1, Flag, _
                    Condition) Then GoTo Rejected
                EvaluateElement = Flag
            Case bfIsBusinessDay
                If Not TryElementDate(Elements(1), D1, Failure) Then GoTo Failed
                If Not CORE_BusinessDays.TryIsBusinessDay(Joint, D1, Flag, _
                    Condition) Then GoTo Rejected
                EvaluateElement = Flag
            Case bfAddBusinessDays
                If Not TryElementDate(Elements(1), D1, Failure) Then GoTo Failed
                If Not TryElementLong(Elements(2), Shift, Failure) Then _
                    GoTo Failed
                If Not CORE_BusinessDays.TryAddBusinessDays(Joint, D1, Shift, _
                    Shifted, Condition) Then GoTo Rejected
                EvaluateElement = Shifted
            Case bfBusinessDaysBetween
                If Not TryElementDate(Elements(1), D1, Failure) Then GoTo Failed
                If Not TryElementDate(Elements(2), D2, Failure) Then GoTo Failed
                If Not CORE_BusinessDays.TryBusinessDaysBetween(Joint, D1, D2, _
                    Counted, Condition) Then GoTo Rejected
                EvaluateElement = Counted
            Case bfRollDate
                If Not TryElementDate(Elements(1), D1, Failure) Then GoTo Failed
                If Not CORE_BusinessDays.TryRollDate(Joint, D1, Rule, Shifted, _
                    Condition) Then GoTo Rejected
                EvaluateElement = Shifted
            Case Else
                'Every function the facade evaluates has its own case above
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Done
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'A value argument was rejected, or passed an error in
        EvaluateElement = Failure
        Exit Function
Rejected:
    'A rule of the calculation rejected the element
        EvaluateElement = CORE_Err.ErrForCondition(Condition)
        Exit Function
Contained:
    'A defect, contained as #VALUE! (data contract, Internal failures)
        EvaluateElement = CORE_Err.ErrValue() ' Error discarded by design: style-ignore: ErrorCapture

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
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.TryElementDate"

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

Private Function TryElementLong( _
    ByVal ValueIn As Variant, _
    ByRef LongOut As Long, _
    ByRef Failure As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                      READ A WHOLE NUMBER AT A POSITION
'------------------------------------------------------------------------------
' PURPOSE
'   Reads one element of a whole-number argument.
'
' WHY THIS EXISTS
'   Each position reads its shift by the data contract's Integer values, and
'   an error passed in is returned unchanged.
'
' INPUTS
'   ValueIn
'     The element.
'
'   LongOut (ByRef, output)
'     Assigned on success: the whole number.
'
'   Failure (ByRef, output)
'     Assigned on failure: the element's Excel error.
'
' RETURNS
'   Boolean
'     True with the number; False with Failure.
'
' BEHAVIOR
'   Unwraps the scalar, returns an error passed in, then parses the number.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CORE_Array.TryUnwrapScalar, CORE_Parse.TryParseLongScalar, CORE_Err
'
' NOTES
'   An element that is itself an array is SHAPE_UNSUPPORTED.
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "KPR_DATES_BUSINESS_DAYS.TryElementLong"

    Dim ScalarOut       As Variant      'The element's single value
    Dim Condition       As KPRCondition 'Condition of a rejected value

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Default outcome is failure
        TryElementLong = False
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
    'Parse the whole number under the data contract's Integer values
        If Not CORE_Parse.TryParseLongScalar(ScalarOut, LongOut, _
            Condition) Then
            Failure = CORE_Err.ErrForCondition(Condition)
            Exit Function
        End If
        TryElementLong = True

End Function
