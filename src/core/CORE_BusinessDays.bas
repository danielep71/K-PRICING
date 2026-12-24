Attribute VB_Name = "CORE_BusinessDays"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_BusinessDays
'------------------------------------------------------------------------------
' PURPOSE
'   The business-day core: the weekend and convention arguments, the
'   Calendar argument read into a joint calendar, and the holiday,
'   business-day, shift, count and roll rules of CALC-11 to CALC-15, and the
'   holiday names and lists of CALC-16.
'
' WHY THIS EXISTS
'   The business-day worksheet functions must judge a date one way only,
'   with no worksheet in reach. This module reads the two calendar arguments
'   of the data contract from plain values and applies the contracts to
'   dates, so that the facade only routes arguments and the tests can drive
'   every rule without Excel.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - TryParseWeekend, Opt_Weekend to seven closed-day flags
'     - TryParseConvention, Convention to a roll convention
'     - TryReadCalendar, a Calendar payload into a CJointCalendar
'     - TryIsHoliday and TryIsBusinessDay, CALC-11 and CALC-12
'     - TryAddBusinessDays, CALC-13
'     - TryBusinessDaysBetween, CALC-14
'     - TryRollDate, CALC-15
'     - TryHolidayName and TryListHolidays, the holiday names and lists of
'       CALC-16
'     - SortSerials, SortUniqueSerials and LowerBound, the list helpers
'       that CJointCalendar shares
'
' ERROR POLICY
'   No member raises to its caller. The Try members return False with a
'   condition of the data contract; an Excel error in Calendar is handed
'   back unchanged with cdCalendarErrorPropagated, and one in Convention is
'   reported with cdConventionErrorPropagated for the caller to return. The
'   module never builds a worksheet error value.
'
' DEPENDENCIES
'   CJointCalendar, CORE_Calendars, CORE_Dates, CORE_Parse, CORE_Array,
'   CORE_Err. No Excel object model. Contracts: CALC-11 to CALC-16 of
'   docs/methodology/CALCULATION_CONTRACTS.md; the calendar, weekend and
'   convention arguments of docs/methodology/DATA_CONTRACT.md
'
' NOTES
'   - The joint calendar is an instance that the call owns: this module
'     keeps no state, as core code holds no mutable run state
'   - The shapes, the capacity and the reading of a Range are the facade's,
'     through M_Ranges: TryReadCalendar receives a plain payload
'   - Option Private Module keeps every member out of the Excel function list.
'     Nothing here is supported API
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The separator of joined codes
    Private Const CODE_SEPARATOR    As String = "+"        'Joins codes in one text

    'The weekend string: seven characters, Monday first
    Private Const WEEKEND_LENGTH    As Long = 7            'Characters of a weekend string
    Private Const CLOSED_EVERY_DAY  As String = "1111111"  'A weekend with no business day

    'The days of a week
    Private Const DAYS_PER_WEEK     As Long = 7            'Days in a week

'------------------------------------------------------------------------------
' PUBLIC ENUMS
'------------------------------------------------------------------------------
    'The roll conventions of CALC-15, as TryParseConvention reads them
    Public Enum KPRRollConvention
        rcFollowing = 1     'FOLLOWING: the first following business day
        rcModFollowing = 2  'MODFOLLOWING: following, unless in the next month
        rcPreceding = 3     'PRECEDING: the first preceding business day
        rcModPreceding = 4  'MODPRECEDING: preceding, unless in the previous month
        rcNone = 5          'NONE: the date unchanged
    End Enum


'
'------------------------------------------------------------------------------
'
'                                  ARGUMENTS
'
'------------------------------------------------------------------------------
'

Public Function TryParseWeekend( _
    ByVal ScalarIn As Variant, _
    ByRef Closed() As Boolean, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                          PARSE THE WEEKEND ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads Opt_Weekend into the weekdays it closes.
'
' WHY THIS EXISTS
'   The weekend follows the convention of WORKDAY.INTL and NETWORKDAYS.INTL
'   (DATA_CONTRACT.md, Weekend argument), so that a formula moves between
'   them unchanged.
'
' INPUTS
'   ScalarIn
'     The control's single element, already unwrapped; an Excel error is the
'     caller's to return.
'
'   Closed (ByRef, output)
'     Assigned on success: a new array 1 to 7, Monday first, True for a
'     closed weekday.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     True with the flags. False with:
'       - cdControlTypeRejected  a Boolean, Null, a Date or another type
'       - cdControlTokenUnknown  a number other than 1 to 7 and 11 to 17, a
'                                fraction beyond the integer tolerance, or a
'                                text that is not seven characters 0 or 1
'       - cdWeekendNoBusinessDay the text 1111111
'
' BEHAVIOR
'   Empty is the default, 1. A number is read by the integer rules, so that
'   1.0000000001 is 1; 1 to 7 close two days, 11 to 17 one day. A text is
'   read character by character, without trimming.
'
' ERROR POLICY
'   Does not raise. Every failure is False with a condition, and leaves
'   Closed unchanged.
'
' DEPENDENCIES
'   CORE_Parse.TryParseLongScalar, WeekendFromNumber
'
' NOTES
'   Number-shaped text such as "1" is text and must be seven characters.
'   Excel returns #NUM! for a weekend number it does not know; the library
'   returns #VALUE! for every invalid control
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.TryParseWeekend"

    Dim Flags()         As Boolean      'The weekdays read
    Dim Number          As Long         'A weekend number
    Dim Text            As String       'A weekend string
    Dim CharIndex       As Long         'Character of the string, then weekday
    Dim Character       As String       'One character
    Dim NumberCondition As KPRCondition 'Condition of the integer rules

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Default outcome is a rejected type
        TryParseWeekend = False
        Condition = cdControlTypeRejected
        ReDim Flags(1 To DAYS_PER_WEEK)

'------------------------------------------------------------------------------
' READ VALUE
'------------------------------------------------------------------------------
    'Route each type to its rule
        Select Case VBA.VarType(ScalarIn)

            'A blank control takes the default, Saturday and Sunday
            Case vbEmpty
                WeekendFromNumber 1, Flags

            'Text: seven characters 0 or 1, Monday first
            Case vbString
                Text = VBA.CStr(ScalarIn)
                Condition = cdControlTokenUnknown
                If VBA.Len(Text) <> WEEKEND_LENGTH Then Exit Function
                For CharIndex = 1 To WEEKEND_LENGTH
                    Character = VBA.Mid$(Text, CharIndex, 1)
                    If Character = "1" Then
                        Flags(CharIndex) = True
                    ElseIf Character <> "0" Then
                        Exit Function
                    End If
                Next CharIndex
                If VBA.StrComp(Text, CLOSED_EVERY_DAY, vbBinaryCompare) = 0 Then
                    Condition = cdWeekendNoBusinessDay
                    Exit Function
                End If

            'Null, Boolean, Date, objects and arrays are no weekend
            Case vbNull, vbBoolean, vbDate, vbObject, vbDataObject, vbError
                Condition = cdControlTypeRejected
                Exit Function

            'A number, by the integer rules, then the weekend numbers
            Case Else
                If Not CORE_Parse.TryParseLongScalar(ScalarIn, Number, NumberCondition) Then
                    If NumberCondition = cdIntegerTypeRejected Then
                        Condition = cdControlTypeRejected
                    Else
                        Condition = cdControlTokenUnknown
                    End If
                    Exit Function
                End If
                Condition = cdControlTokenUnknown
                If Not WeekendFromNumber(Number, Flags) Then Exit Function

        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The weekdays read, copied into a new array
        ReDim Closed(1 To DAYS_PER_WEEK)
        For CharIndex = 1 To DAYS_PER_WEEK
            Closed(CharIndex) = Flags(CharIndex)
        Next CharIndex
        Condition = cdNone
        TryParseWeekend = True

End Function

Public Function TryParseConvention( _
    ByVal ScalarIn As Variant, _
    ByRef Convention As KPRRollConvention, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                        PARSE THE CONVENTION ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads Convention into the roll convention it names.
'
' WHY THIS EXISTS
'   CALC-15 takes its convention as a token or an alias of the data contract
'   (DATA_CONTRACT.md, Convention argument); one reader keeps every caller
'   on the same list.
'
' INPUTS
'   ScalarIn
'     The argument's single element, already unwrapped.
'
'   Convention (ByRef, output)
'     Assigned on success: the convention named.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     True with the convention. False with:
'       - cdSettingBlank              Empty
'       - cdConventionUnknown         text that is no token or alias, empty
'                                     text included
'       - cdConventionErrorPropagated an Excel error, which the caller
'                                     returns unchanged
'       - cdConventionTypeRejected    any other type: a number, a Boolean,
'                                     Null, a Date, an object or an array
'
' BEHAVIOR
'   Text is compared after removing ASCII spaces and tabs before and after
'   it and folding a-z to A-Z, so that " mf " is MODFOLLOWING. The tokens
'   and aliases:
'     - FOLLOWING, F
'     - MODFOLLOWING, MF, MODIFIED FOLLOWING
'     - PRECEDING, P
'     - MODPRECEDING, MP, MODIFIED PRECEDING
'     - NONE, UNADJUSTED, U
'
' ERROR POLICY
'   Does not raise. Every failure is False with a condition, and leaves
'   Convention unchanged.
'
' DEPENDENCIES
'   CORE_Parse.AsciiTrim, CORE_Parse.AsciiUpper
'
' NOTES
'   The blanks inside MODIFIED FOLLOWING are compared as written: one space
'
' UPDATED
'   2026-12-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.TryParseConvention"

    Dim Folded          As String               'The text trimmed and folded
    Dim Named           As KPRRollConvention    'The convention read

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Default outcome is a rejected type
        TryParseConvention = False
        Condition = cdConventionTypeRejected

'------------------------------------------------------------------------------
' READ VALUE
'------------------------------------------------------------------------------
    'Route each type to its rule
        Select Case VBA.VarType(ScalarIn)

            'A blank setting names no convention
            Case vbEmpty
                Condition = cdSettingBlank
                Exit Function

            'An Excel error is the caller's to return
            Case vbError
                Condition = cdConventionErrorPropagated
                Exit Function

            'Text: a token or an alias
            Case vbString
                Folded = CORE_Parse.AsciiUpper(CORE_Parse.AsciiTrim(VBA.CStr(ScalarIn)))
                Select Case Folded
                    Case "FOLLOWING", "F"
                        Named = rcFollowing
                    Case "MODFOLLOWING", "MF", "MODIFIED FOLLOWING"
                        Named = rcModFollowing
                    Case "PRECEDING", "P"
                        Named = rcPreceding
                    Case "MODPRECEDING", "MP", "MODIFIED PRECEDING"
                        Named = rcModPreceding
                    Case "NONE", "UNADJUSTED", "U"
                        Named = rcNone
                    Case Else
                        Condition = cdConventionUnknown
                        Exit Function
                End Select

            'Numbers, Booleans, Null, dates, objects and arrays are no convention
            Case Else
                Exit Function

        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The convention read
        Convention = Named
        Condition = cdNone
        TryParseConvention = True

End Function

Public Function TryReadCalendar( _
    ByRef Payload As Variant, _
    ByVal Kind As KPRArgShape, _
    ByVal RowCount As Long, _
    ByVal ColCount As Long, _
    ByVal Calendar As CJointCalendar, _
    ByRef PassedError As Variant, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                          READ THE CALENDAR ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a Calendar argument, by rows, into a joint calendar of built-in
'   codes and user holidays with their descriptions.
'
' WHY THIS EXISTS
'   Calendar is a setting argument, read whole for the call: every element
'   that is not blank must be read, and one that cannot be read rejects the
'   call, because a calendar with one holiday missing still returns
'   plausible dates (DATA_CONTRACT.md, Calendar argument).
'
' INPUTS
'   Payload
'     The argument as M_Ranges.TryReadArgument returns it: a scalar, or a
'     1-based two-dimensional array.
'
'   Kind, RowCount, ColCount
'     Its shape, as M_Ranges.TryDescribeArgument returns it.
'
'   Calendar
'     A new joint calendar, filled on success and partly on failure.
'
'   PassedError (ByRef, output)
'     Assigned only with cdCalendarErrorPropagated: the error passed in.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     True when every row was read and the calendar names a code or a date.
'     False with:
'       - cdCalendarListShape        a third column, a description beside a
'                                    code or a blank, or a description that
'                                    is not text
'       - cdCalendarErrorPropagated  an Excel error in the first column
'       - cdCalendarTypeRejected     a Boolean, Null or another type
'       - cdCalendarListWindow       a date outside the window
'       - cdCalendarUnknown          other text, or an empty part between +
'       - cdSettingBlank             no code and no date
'
' BEHAVIOR
'   Rejects a third column before any cell is read. Then reads each row:
'   a blank first column with a blank second column is skipped; exact ISO
'   date text, a number or a Date is a user holiday, its second column the
'   description; any other text is codes joined with +, each a code or an
'   alias. The first row that cannot be read decides the condition.
'
' ERROR POLICY
'   Does not raise. Every failure is False with a condition.
'
' DEPENDENCIES
'   CORE_Array.ElementAt, CORE_Parse.TryParseDateScalar, ReadCodes,
'   CJointCalendar (TryAddCode, AddHoliday, IsBlank)
'
' NOTES
'   - Text that looks like a date in another form, or like a number, names
'     no calendar: CALENDAR_UNKNOWN. A cell is never guessed
'   - The shape, the capacity and SHAPE_UNSUPPORTED are checked by the
'     caller before the payload exists
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.TryReadCalendar"

    Dim RowIndex        As Long         'Row being read
    Dim FirstValue      As Variant      'Code or date of the row
    Dim Label           As Variant      'Description of the row
    Dim Holiday         As Date         'The user holiday read
    Dim DateCondition   As KPRCondition 'Condition of the date rules

'------------------------------------------------------------------------------
' VALIDATE SHAPE
'------------------------------------------------------------------------------
    'A third column is refused before any cell is read
        TryReadCalendar = False
        Condition = cdCalendarListShape
        If ColCount > 2 Then Exit Function

'------------------------------------------------------------------------------
' READ ROWS
'------------------------------------------------------------------------------
    'Each row: a code or a date, then its description
        For RowIndex = 1 To RowCount
            FirstValue = CORE_Array.ElementAt(Payload, Kind, RowIndex, 1)
            Label = Empty
            If ColCount = 2 Then Label = CORE_Array.ElementAt(Payload, Kind, RowIndex, 2)
            Select Case VBA.VarType(FirstValue)

                'A blank row is skipped; a description beside a blank is not
                Case vbEmpty
                    If Not VBA.IsEmpty(Label) Then
                        Condition = cdCalendarListShape
                        Exit Function
                    End If

                'An Excel error rejects the call with itself
                Case vbError
                    PassedError = FirstValue
                    Condition = cdCalendarErrorPropagated
                    Exit Function

                'Null and Boolean are no calendar
                Case vbNull, vbBoolean, vbObject, vbDataObject
                    Condition = cdCalendarTypeRejected
                    Exit Function

                'Text: an ISO date, or codes joined with +
                Case vbString
                    If CORE_Parse.TryParseDateScalar(FirstValue, Holiday, DateCondition) Then
                        If Not TryAddHoliday(Calendar, Holiday, Label, Condition) Then Exit Function
                    ElseIf DateCondition = cdDateWindow Then
                        Condition = cdCalendarListWindow
                        Exit Function
                    Else
                        If Not ReadCodes(VBA.CStr(FirstValue), Calendar, Condition) Then Exit Function
                        If Not VBA.IsEmpty(Label) Then
                            Condition = cdCalendarListShape
                            Exit Function
                        End If
                    End If

                'A number or a Date: a user holiday
                Case Else
                    If Not CORE_Parse.TryParseDateScalar(FirstValue, Holiday, DateCondition) Then
                        If DateCondition = cdDateWindow Then
                            Condition = cdCalendarListWindow
                        Else
                            Condition = cdCalendarTypeRejected
                        End If
                        Exit Function
                    End If
                    If Not TryAddHoliday(Calendar, Holiday, Label, Condition) Then Exit Function

            End Select
        Next RowIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'A calendar that names nothing is blank
        If Calendar.IsBlank() Then
            Condition = cdSettingBlank
            Exit Function
        End If
        Condition = cdNone
        TryReadCalendar = True

End Function

'
'------------------------------------------------------------------------------
'
'                                 BUSINESS DAYS
'
'------------------------------------------------------------------------------
'

Public Function TryIsHoliday( _
    ByVal Calendar As CJointCalendar, _
    ByVal DateIn As Date, _
    ByRef Result As Boolean, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                       TEST WHETHER A DATE IS A HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a joint calendar closes a date as a holiday.
'
' WHY THIS EXISTS
'   CALC-11: KPR_Dates_IsHoliday, and the holiday half of CALC-12.
'
' INPUTS
'   Calendar
'     The call's joint calendar.
'
'   DateIn
'     A date inside the window.
'
'   Result (ByRef, output)
'     Assigned on success: True for a holiday.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or cdCalendarCoverage.
'
' RETURNS
'   Boolean
'     True with the answer; False with cdCalendarCoverage for a date that a
'     built-in calendar of the call does not cover.
'
' BEHAVIOR
'   Checks the coverage, then asks the joint calendar. The weekend plays no
'   part (CALC-11 step 4).
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar (IsCovered, IsHoliday)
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
    Const PROC_NAME     As String = "CORE_BusinessDays.TryIsHoliday"

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A date outside a built-in calendar's coverage is refused
        TryIsHoliday = False
        Condition = cdCalendarCoverage
        If Not Calendar.IsCovered(DateIn) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Membership in the joint calendar
        Result = Calendar.IsHoliday(DateIn)
        Condition = cdNone
        TryIsHoliday = True

End Function

Public Function TryIsBusinessDay( _
    ByVal Calendar As CJointCalendar, _
    ByVal DateIn As Date, _
    ByRef Result As Boolean, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                    TEST WHETHER A DATE IS A BUSINESS DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a date is neither on the weekend nor a holiday.
'
' WHY THIS EXISTS
'   CALC-12 step 2: KPR_Dates_IsBusinessDay.
'
' INPUTS
'   Calendar
'     The call's joint calendar, its weekend set.
'
'   DateIn
'     A date inside the window.
'
'   Result (ByRef, output)
'     Assigned on success: True for a business day.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or cdCalendarCoverage.
'
' RETURNS
'   Boolean
'     True with the answer; False with cdCalendarCoverage for a date that a
'     built-in calendar of the call does not cover, even a weekend day.
'
' BEHAVIOR
'   Checks the coverage first, so that which dates are refused never
'   depends on the answer, then tests the weekend and the holidays.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar (IsCovered, IsWeekend, IsHoliday)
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
    Const PROC_NAME     As String = "CORE_BusinessDays.TryIsBusinessDay"

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A date outside a built-in calendar's coverage is refused
        TryIsBusinessDay = False
        Condition = cdCalendarCoverage
        If Not Calendar.IsCovered(DateIn) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Open on the weekend test and not a holiday
        If Calendar.IsWeekend(DateIn) Then
            Result = False
        Else
            Result = Not Calendar.IsHoliday(DateIn)
        End If
        Condition = cdNone
        TryIsBusinessDay = True

End Function

Public Function TryAddBusinessDays( _
    ByVal Calendar As CJointCalendar, _
    ByVal DateIn As Date, _
    ByVal Shift As Long, _
    ByRef Result As Date, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                        SHIFT A DATE BY BUSINESS DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the date a signed number of business days away.
'
' WHY THIS EXISTS
'   CALC-13: KPR_Dates_AddBusinessDays, which follows WORKDAY.INTL.
'
' INPUTS
'   Calendar
'     The call's joint calendar, its weekend set.
'
'   DateIn
'     The start date, inside the window.
'
'   Shift
'     The signed number of business days.
'
'   Result (ByRef, output)
'     Assigned on success: the shifted date.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     True with the date. False with cdCalendarCoverage when DateIn, or a
'     day the walk must reach, lies outside a built-in calendar's coverage,
'     or cdResultWindow when the walk leaves the window.
'
' BEHAVIOR
'   - DateIn must be covered, whatever the shift
'   - A shift of zero returns DateIn unchanged, even when it is closed
'     (CALC-13 step 3)
'   - A shift of n returns the nth business day after DateIn, which is
'     never counted; -n the nth before it (steps 1 and 2)
'   - The answer is the first day at which the count of business days from
'     DateIn reaches n; it is found by counting whole weeks, then by
'     bisection, so a long shift costs no more than a short one
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar (IsCovered, FirstDay, LastDay, CountBusinessDays),
'   FindForward, FindBackward
'
' NOTES
'   The walk stops at the first day outside the window or the coverage,
'   whichever it meets first (Business-day contracts, Walks). With a
'   built-in calendar the coverage lies inside the window and is met first
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.TryAddBusinessDays"

    Dim FoundSerial     As Long         'The shifted date, as a serial
    Dim LimitCondition  As KPRCondition 'Condition of a walk past the limit

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A start date outside a built-in calendar's coverage is refused
        TryAddBusinessDays = False
        Condition = cdCalendarCoverage
        If Not Calendar.IsCovered(DateIn) Then Exit Function
    'The limit a walk meets first: the coverage, or else the window
        If Calendar.HasBuiltIn() Then
            LimitCondition = cdCalendarCoverage
        Else
            LimitCondition = cdResultWindow
        End If

'------------------------------------------------------------------------------
' SHIFT DATE
'------------------------------------------------------------------------------
    'A zero shift returns the start date unchanged
        If Shift = 0 Then
            Result = DateIn
            Condition = cdNone
            TryAddBusinessDays = True
            Exit Function
        End If
    'Walk forward or backward to the nth business day
        If Shift > 0 Then
            If Not FindForward(Calendar, VBA.CLng(DateIn), VBA.CDbl(Shift), FoundSerial) Then
                Condition = LimitCondition
                Exit Function
            End If
        Else
            If Not FindBackward(Calendar, VBA.CLng(DateIn), -VBA.CDbl(Shift), FoundSerial) Then
                Condition = LimitCondition
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The shifted date
        Result = VBA.CDate(FoundSerial)
        Condition = cdNone
        TryAddBusinessDays = True

End Function

Public Function TryBusinessDaysBetween( _
    ByVal Calendar As CJointCalendar, _
    ByVal StartDate As Date, _
    ByVal EndDate As Date, _
    ByRef Result As Long, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                  COUNT THE BUSINESS DAYS BETWEEN TWO DATES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the signed number of business days from one date to another.
'
' WHY THIS EXISTS
'   CALC-14: KPR_Dates_BusinessDaysBetween, the shift that
'   KPR_Dates_AddBusinessDays needs to reach EndDate.
'
' INPUTS
'   Calendar
'     The call's joint calendar, its weekend set.
'
'   StartDate
'     The start date, inside the window.
'
'   EndDate
'     The end date, inside the window.
'
'   Result (ByRef, output)
'     Assigned on success: the signed count.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or cdCalendarCoverage.
'
' RETURNS
'   Boolean
'     True with the count. False with cdCalendarCoverage when either date
'     lies outside a built-in calendar's coverage.
'
' BEHAVIOR
'   - StartDate before EndDate: the business days after StartDate up to and
'     including EndDate (CALC-14 step 1)
'   - StartDate after EndDate: minus the business days before StartDate
'     down to and including EndDate (step 2)
'   - Equal dates: 0 (step 3)
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar (IsCovered, CountBusinessDays)
'
' NOTES
'   The coverage is a run of whole years, so two covered dates cover every
'   day between them
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.TryBusinessDaysBetween"

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Both dates must be covered
        TryBusinessDaysBetween = False
        Condition = cdCalendarCoverage
        If Not Calendar.IsCovered(StartDate) Then Exit Function
        If Not Calendar.IsCovered(EndDate) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Exclude the start, include the end, in the direction of travel
        If StartDate < EndDate Then
            Result = Calendar.CountBusinessDays(StartDate + 1, EndDate)
        ElseIf StartDate > EndDate Then
            Result = -Calendar.CountBusinessDays(EndDate, StartDate - 1)
        Else
            Result = 0
        End If
        Condition = cdNone
        TryBusinessDaysBetween = True

End Function

Public Function TryRollDate( _
    ByVal Calendar As CJointCalendar, _
    ByVal DateIn As Date, _
    ByVal Convention As KPRRollConvention, _
    ByRef Result As Date, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                   ROLL A DATE BY A BUSINESS DAY CONVENTION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a date moved to a business day by a roll convention.
'
' WHY THIS EXISTS
'   CALC-15: KPR_Dates_RollDate, the FpML business day conventions.
'
' INPUTS
'   Calendar
'     The call's joint calendar, its weekend set.
'
'   DateIn
'     The date to roll, inside the window.
'
'   Convention
'     The roll convention, as TryParseConvention read it.
'
'   Result (ByRef, output)
'     Assigned on success: the rolled date.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     True with the date. False with cdCalendarCoverage when DateIn, or a
'     day the walk must reach, lies outside a built-in calendar's coverage,
'     or cdResultWindow when the walk leaves the window.
'
' BEHAVIOR
'   - DateIn must be covered, under every convention
'   - NONE returns DateIn unchanged, even when it is closed (CALC-15 step 6)
'   - A business day is returned unchanged (step 1)
'   - FOLLOWING and PRECEDING walk to the first business day after or
'     before DateIn (steps 2 and 4)
'   - MODFOLLOWING walks forward when a business day is left in the month
'     after DateIn, and back otherwise; MODPRECEDING mirrors it (steps 3, 5
'     and 7)
'
' ERROR POLICY
'   Does not raise. An unknown convention is False with
'   cdConventionUnknown, which no caller that reads its convention with
'   TryParseConvention can meet.
'
' DEPENDENCIES
'   CJointCalendar (IsCovered, HasBuiltIn, IsWeekend, IsHoliday,
'   CountBusinessDays), CORE_Dates (BeginOfMonth, EndOfMonth), FindForward,
'   FindBackward
'
' NOTES
'   A modified convention looks for a business day only up to the end, or
'   from the start, of DateIn's month before it falls back (Decision (#92)):
'   the first following day lies in the next month exactly when none is
'   left in this one, so the answer is the definition's, and a date in the
'   last month the calendar judges falls back instead of failing on a day
'   it does not need
'
' UPDATED
'   2026-12-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.TryRollDate"

    Dim Serial          As Long         'DateIn, as a serial
    Dim FoundSerial     As Long         'The rolled date, as a serial
    Dim Forward         As Boolean      'True to walk forward, False back
    Dim LimitCondition  As KPRCondition 'Condition of a walk past the limit
    Dim MonthEdge       As Date         'The month's last or first day

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A date outside a built-in calendar's coverage is refused
        TryRollDate = False
        Condition = cdCalendarCoverage
        If Not Calendar.IsCovered(DateIn) Then Exit Function
    'The limit a walk meets first: the coverage, or else the window
        If Calendar.HasBuiltIn() Then
            LimitCondition = cdCalendarCoverage
        Else
            LimitCondition = cdResultWindow
        End If

'------------------------------------------------------------------------------
' KEEP DATE
'------------------------------------------------------------------------------
    'NONE, and a business day under every convention, keep the date
        If Convention = rcNone Then
            Result = DateIn
            Condition = cdNone
            TryRollDate = True
            Exit Function
        End If
        If Not Calendar.IsWeekend(DateIn) Then
            If Not Calendar.IsHoliday(DateIn) Then
                Result = DateIn
                Condition = cdNone
                TryRollDate = True
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' CHOOSE DIRECTION
'------------------------------------------------------------------------------
    'The direction of the walk; a modified convention turns back when its
    'month has no business day left in that direction
        Serial = VBA.CLng(DateIn)
        Select Case Convention
            Case rcFollowing
                Forward = True
            Case rcPreceding
                Forward = False
            Case rcModFollowing
                MonthEdge = CORE_Dates.EndOfMonth(DateIn)
                Forward = False
                If MonthEdge > DateIn Then
                    Forward = Calendar.CountBusinessDays(DateIn + 1, MonthEdge) > 0
                End If
            Case rcModPreceding
                MonthEdge = CORE_Dates.BeginOfMonth(DateIn)
                Forward = True
                If MonthEdge < DateIn Then
                    Forward = Calendar.CountBusinessDays(MonthEdge, DateIn - 1) = 0
                End If
            Case Else
                Condition = cdConventionUnknown
                Exit Function
        End Select

'------------------------------------------------------------------------------
' ROLL DATE
'------------------------------------------------------------------------------
    'Walk to the first business day in that direction
        If Forward Then
            If Not FindForward(Calendar, Serial, 1#, FoundSerial) Then
                Condition = LimitCondition
                Exit Function
            End If
        Else
            If Not FindBackward(Calendar, Serial, 1#, FoundSerial) Then
                Condition = LimitCondition
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The rolled date
        Result = VBA.CDate(FoundSerial)
        Condition = cdNone
        TryRollDate = True

End Function

'
'------------------------------------------------------------------------------
'
'                                   LISTINGS
'
'------------------------------------------------------------------------------
'

Public Function TryHolidayName( _
    ByVal Calendar As CJointCalendar, _
    ByVal DateIn As Date, _
    ByRef Result As String, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                          NAME THE HOLIDAY ON A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of the holiday on a date, or empty text on a date the
'   joint calendar does not close.
'
' WHY THIS EXISTS
'   CALC-16 steps 3 and 4: KPR_Dates_HolidayName.
'
' INPUTS
'   Calendar
'     The call's joint calendar.
'
'   DateIn
'     A date inside the window.
'
'   Result (ByRef, output)
'     Assigned on success: the joined names, or vbNullString.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or cdCalendarCoverage.
'
' RETURNS
'   Boolean
'     True with the name. False with cdCalendarCoverage when DateIn lies
'     outside a built-in calendar's coverage.
'
' BEHAVIOR
'   Checks the coverage, then asks the joint calendar for the name.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar (IsCovered, HolidayName)
'
' NOTES
'   A date is refused outside the coverage even when no calendar would
'   close it: which inputs are refused never depends on the answer
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'A date outside a built-in calendar's coverage is refused
        TryHolidayName = False
        Condition = cdCalendarCoverage
        If Not Calendar.IsCovered(DateIn) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The name in the joint calendar
        Result = Calendar.HolidayName(DateIn)
        Condition = cdNone
        TryHolidayName = True

End Function

Public Function TryListHolidays( _
    ByVal Calendar As CJointCalendar, _
    ByVal StartDate As Date, _
    ByVal EndDate As Date, _
    ByRef Dates() As Date, _
    ByRef NameList() As String, _
    ByRef Count As Long, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                     LIST THE HOLIDAYS BETWEEN TWO DATES
'------------------------------------------------------------------------------
' PURPOSE
'   Lists the holidays of a joint calendar from one date to another, both
'   included, with their names.
'
' WHY THIS EXISTS
'   CALC-16 steps 5 and 6: KPR_Dates_Holidays returns a list of two
'   columns, which cannot spill when it is empty or longer than the common
'   cap allows.
'
' INPUTS
'   Calendar
'     The call's joint calendar.
'
'   StartDate
'     The first day, inside the window.
'
'   EndDate
'     The last day, inside the window.
'
'   Dates (ByRef, output)
'     Assigned on success: a new array (1 To Count) of the holidays, in
'     ascending order.
'
'   NameList (ByRef, output)
'     Assigned on success: a new array (1 To Count), the name of each.
'
'   Count (ByRef, output)
'     Assigned on success: the number of holidays, at least 1.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     True with at least one holiday. False with:
'       - cdCalendarCoverage  StartDate or EndDate outside a built-in
'                             calendar's coverage
'       - cdHolidaysNone      StartDate after EndDate, or no holiday
'                             between them
'       - cdCapacityExceeded  more holidays than two columns can return
'                             under the common cap
'
' BEHAVIOR
'   Checks the coverage of StartDate, then of EndDate; then lists the
'   holidays through the joint calendar and checks the list.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar (IsCovered, ListHolidays), CORE_Array.CheckCapacity
'
' NOTES
'   - Both ends are judged before the range is: the coverage is one run of
'     years, so it holds every day between two covered dates, and a
'     reversed range is refused only once its ends are known to be covered
'   - Two columns of more than 50,000 rows make more elements than
'     CORE_Array.MAX_ELEMENTS
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.TryListHolidays"

    Dim Listed      As Long     'Holidays listed

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Both ends must lie inside every built-in calendar's coverage
        TryListHolidays = False
        Condition = cdCalendarCoverage
        If Not Calendar.IsCovered(StartDate) Then Exit Function
        If Not Calendar.IsCovered(EndDate) Then Exit Function

'------------------------------------------------------------------------------
' LIST HOLIDAYS
'------------------------------------------------------------------------------
    'A reversed range, or one with no holiday, has no row to return
        Condition = cdHolidaysNone
        Listed = Calendar.ListHolidays(StartDate, EndDate, Dates, NameList)
        If Listed = 0 Then Exit Function
    'Two columns must fit under the common cap
        If Not CORE_Array.CheckCapacity(Listed, 2, Condition) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The holidays and their names
        Count = Listed
        Condition = cdNone
        TryListHolidays = True

End Function

'
'------------------------------------------------------------------------------
'
'                                 LIST HELPERS
'
'------------------------------------------------------------------------------
'

Public Sub SortSerials( _
    ByRef Days() As Long, _
    ByRef Labels() As String, _
    ByVal Count As Long)
'
'------------------------------------------------------------------------------
'                         SORT DAYS WITH THEIR LABELS
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts the first Count days of a list in ascending order, keeping each
'   label beside its day and equal days in their original order.
'
' WHY THIS EXISTS
'   A user holiday list may hold up to 100,000 dates in any order; a date
'   given twice keeps the description of its first row.
'
' INPUTS
'   Days
'     The days, as serials, sorted in place.
'
'   Labels
'     Their labels, moved with them.
'
'   Count
'     The days to sort, from position 1.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A bottom-up merge sort, which is stable and takes n log n steps.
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
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.SortSerials"

    Dim SpareDays()     As Long     'Merge target for the days
    Dim SpareLabels()   As String   'Merge target for the labels
    Dim Width           As Long     'Length of the runs being merged
    Dim LeftStart       As Long     'First position of the left run
    Dim LeftEnd         As Long     'Last position of the left run
    Dim RightEnd        As Long     'Last position of the right run
    Dim LeftCursor      As Long     'Next day of the left run
    Dim RightCursor     As Long     'Next day of the right run
    Dim Target          As Long     'Next position written
    Dim Position        As Long     'Position copied back

'------------------------------------------------------------------------------
' SORT LIST
'------------------------------------------------------------------------------
    'Nothing to do for one day or none
        If Count < 2 Then Exit Sub
        ReDim SpareDays(1 To Count)
        ReDim SpareLabels(1 To Count)
    'Merge runs of doubling width
        Width = 1
        Do While Width < Count
            LeftStart = 1
            Do While LeftStart <= Count
                LeftEnd = LeftStart + Width - 1
                If LeftEnd > Count Then LeftEnd = Count
                RightEnd = LeftEnd + Width
                If RightEnd > Count Then RightEnd = Count
                LeftCursor = LeftStart
                RightCursor = LeftEnd + 1
                For Target = LeftStart To RightEnd
                    If RightCursor > RightEnd Then
                        SpareDays(Target) = Days(LeftCursor)
                        SpareLabels(Target) = Labels(LeftCursor)
                        LeftCursor = LeftCursor + 1
                    ElseIf LeftCursor > LeftEnd Then
                        SpareDays(Target) = Days(RightCursor)
                        SpareLabels(Target) = Labels(RightCursor)
                        RightCursor = RightCursor + 1
                    ElseIf Days(RightCursor) < Days(LeftCursor) Then
                        SpareDays(Target) = Days(RightCursor)
                        SpareLabels(Target) = Labels(RightCursor)
                        RightCursor = RightCursor + 1
                    Else
                        SpareDays(Target) = Days(LeftCursor)
                        SpareLabels(Target) = Labels(LeftCursor)
                        LeftCursor = LeftCursor + 1
                    End If
                Next Target
                LeftStart = RightEnd + 1
            Loop
            For Position = 1 To Count
                Days(Position) = SpareDays(Position)
                Labels(Position) = SpareLabels(Position)
            Next Position
            Width = 2 * Width
        Loop

End Sub

Public Function SortUniqueSerials( _
    ByRef Days() As Long, _
    ByVal Count As Long) As Long
'
'------------------------------------------------------------------------------
'                         SORT DAYS AND KEEP EACH ONCE
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts the first Count days of a list and removes repeated days.
'
' WHY THIS EXISTS
'   Two calendars of a joint calendar, or a calendar and a user list, may
'   close the same day; it is one closed day.
'
' INPUTS
'   Days
'     The days, as serials, sorted in place; the distinct days come first.
'
'   Count
'     The days to sort, from position 1.
'
' RETURNS
'   Long
'     The number of distinct days.
'
' BEHAVIOR
'   Sorts with SortSerials, then keeps the first of each run of equal days.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   SortSerials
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
    Const PROC_NAME     As String = "CORE_BusinessDays.SortUniqueSerials"

    Dim Labels()    As String   'Unused labels for the sort
    Dim Source      As Long     'Day being kept or dropped
    Dim Kept        As Long     'Days kept

'------------------------------------------------------------------------------
' SORT LIST
'------------------------------------------------------------------------------
    'Nothing to do for one day or none
        SortUniqueSerials = Count
        If Count < 2 Then Exit Function
    'Sort, then keep the first of each run
        ReDim Labels(1 To Count)
        SortSerials Days, Labels, Count
        Kept = 1
        For Source = 2 To Count
            If Days(Source) <> Days(Kept) Then
                Kept = Kept + 1
                Days(Kept) = Days(Source)
            End If
        Next Source
        SortUniqueSerials = Kept

End Function

Public Function LowerBound( _
    ByRef Days() As Long, _
    ByVal Count As Long, _
    ByVal Serial As Long) As Long
'
'------------------------------------------------------------------------------
'                    FIND THE FIRST DAY NOT BEFORE A SERIAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of the first day, among the first Count days of a
'   sorted list, that is not before a serial.
'
' WHY THIS EXISTS
'   Membership and counts over a sorted list of closed days are both
'   answered by bisection.
'
' INPUTS
'   Days
'     The days, as serials, sorted.
'
'   Count
'     The days searched, from position 1.
'
'   Serial
'     The serial sought.
'
' RETURNS
'   Long
'     A position from 1 to Count + 1; Count + 1 when every day is before
'     Serial.
'
' BEHAVIOR
'   Halves the searched positions until one remains.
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
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.LowerBound"

    Dim Low     As Long 'First position that may be the answer
    Dim High    As Long 'Last position that may be the answer
    Dim Middle  As Long 'Position tested

'------------------------------------------------------------------------------
' SEARCH LIST
'------------------------------------------------------------------------------
    'The answer lies from 1 to Count + 1
        Low = 1
        High = Count + 1
        Do While Low < High
            Middle = (Low + High) \ 2
            If Days(Middle) < Serial Then
                Low = Middle + 1
            Else
                High = Middle
            End If
        Loop
        LowerBound = Low

End Function

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function WeekendFromNumber( _
    ByVal Number As Long, _
    ByRef Flags() As Boolean) As Boolean
'
'------------------------------------------------------------------------------
'                     SET THE WEEKEND OF A WEEKEND NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   Sets the flags of a weekend number: 1 to 7 close two days, 11 to 17 one.
'
' WHY THIS EXISTS
'   The weekend numbers are those of WORKDAY.INTL (SRC-52), and the default
'   weekend is the number 1.
'
' INPUTS
'   Number
'     A whole number.
'
'   Flags
'     Seven flags, Monday first, all False; the closed days are set True.
'
' RETURNS
'   Boolean
'     True for a known number; False, with the flags unchanged, otherwise.
'
' BEHAVIOR
'   1 is Saturday and Sunday, 2 Sunday and Monday, ... 7 Friday and Saturday;
'   11 is Sunday, 12 Monday, ... 17 Saturday. Flags are Monday first, so
'   Saturday is 6 and Sunday 7.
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
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.WeekendFromNumber"

    Dim FirstDay    As Long 'First closed weekday, Monday = 1

'------------------------------------------------------------------------------
' SET FLAGS
'------------------------------------------------------------------------------
    'Two days from Saturday on, or one day from Sunday on
        WeekendFromNumber = True
        If Number >= 1 And Number <= 7 Then
            FirstDay = ((Number + 4) Mod DAYS_PER_WEEK) + 1
            Flags(FirstDay) = True
            Flags((FirstDay Mod DAYS_PER_WEEK) + 1) = True
        ElseIf Number >= 11 And Number <= 17 Then
            Flags(((Number - 5) Mod DAYS_PER_WEEK) + 1) = True
        Else
            WeekendFromNumber = False
        End If

End Function

Private Function TryAddHoliday( _
    ByVal Calendar As CJointCalendar, _
    ByVal Holiday As Date, _
    ByVal Label As Variant, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                      ADD A USER HOLIDAY WITH ITS LABEL
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a user holiday whose description is text or blank.
'
' WHY THIS EXISTS
'   A second column holds the description of the user holiday on its row, as
'   text, or is blank (DATA_CONTRACT.md, Calendar argument).
'
' INPUTS
'   Calendar
'     The joint calendar being read.
'
'   Holiday
'     The user holiday, inside the window.
'
'   Label
'     The second column of its row, Empty when there is none.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or cdCalendarListShape.
'
' RETURNS
'   Boolean
'     True when added; False with cdCalendarListShape for a description
'     that is neither text nor blank.
'
' BEHAVIOR
'   Adds the holiday with its text, or with an empty description.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar.AddHoliday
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
    Const PROC_NAME     As String = "CORE_BusinessDays.TryAddHoliday"

'------------------------------------------------------------------------------
' ADD HOLIDAY
'------------------------------------------------------------------------------
    'Text or blank, nothing else
        TryAddHoliday = False
        Condition = cdCalendarListShape
        If VBA.IsEmpty(Label) Then
            Calendar.AddHoliday Holiday, vbNullString
        ElseIf VBA.VarType(Label) = vbString Then
            Calendar.AddHoliday Holiday, VBA.CStr(Label)
        Else
            Exit Function
        End If
        Condition = cdNone
        TryAddHoliday = True

End Function

Private Function ReadCodes( _
    ByVal TextIn As String, _
    ByVal Calendar As CJointCalendar, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                           READ CODES JOINED WITH +
'------------------------------------------------------------------------------
' PURPOSE
'   Adds each code or alias of a text that joins them with +.
'
' WHY THIS EXISTS
'   One text may join codes with +, such as EUTA+USNY (DATA_CONTRACT.md,
'   Calendar codes).
'
' INPUTS
'   TextIn
'     The text of one Calendar cell that is no ISO date.
'
'   Calendar
'     The joint calendar being read.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or cdCalendarUnknown.
'
' RETURNS
'   Boolean
'     True when every part names a calendar; False with cdCalendarUnknown
'     for a part that does not, an empty part included.
'
' BEHAVIOR
'   Splits the text at each +, then adds each part through TryAddCode, which
'   removes the blanks around it.
'
' ERROR POLICY
'   Does not raise.
'
' DEPENDENCIES
'   CJointCalendar.TryAddCode
'
' NOTES
'   Empty text splits into no part and names no calendar
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.ReadCodes"

    Dim Parts()     As String   'The joined parts
    Dim PartIndex   As Long     'Part being added

'------------------------------------------------------------------------------
' ADD CODES
'------------------------------------------------------------------------------
    'Each part is one code or alias; an empty part names nothing
        ReadCodes = False
        Parts = VBA.Split(TextIn, CODE_SEPARATOR)
        Condition = cdCalendarUnknown
        If UBound(Parts) < 0 Then Exit Function
        For PartIndex = 0 To UBound(Parts)
            If Not Calendar.TryAddCode(Parts(PartIndex), Condition) Then Exit Function
        Next PartIndex
        ReadCodes = True

End Function

Private Function FindForward( _
    ByVal Calendar As CJointCalendar, _
    ByVal StartSerial As Long, _
    ByVal Needed As Double, _
    ByRef FoundSerial As Long) As Boolean
'
'------------------------------------------------------------------------------
'                    FIND THE NTH BUSINESS DAY AFTER A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Finds the first day after StartSerial at which Needed business days
'   have been counted, StartSerial excluded.
'
' WHY THIS EXISTS
'   CALC-13 step 1, without stepping day by day: a shift of millions of
'   days costs a few counts.
'
' INPUTS
'   Calendar
'     The call's joint calendar, its weekend set.
'
'   StartSerial
'     The start date, as a serial.
'
'   Needed
'     The business days to count, at least 1.
'
'   FoundSerial (ByRef, output)
'     Assigned on success: the day reached, as a serial.
'
' RETURNS
'   Boolean
'     True with FoundSerial; False when the calendar's last day comes first.
'
' BEHAVIOR
'   Widens a probe by the whole weeks that the missing business days need
'   at least, until it holds Needed business days, then bisects between the
'   start and the probe.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CJointCalendar (LastDay, OpenPerWeek, CountBusinessDays)
'
' NOTES
'   The count up to a day grows with the day, so the bisection finds the
'   first day it reaches Needed: a business day
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.FindForward"

    Dim Limit        As Long    'Last day the calendar judges
    Dim ProbeSerial  As Double  'A day far enough, while widening
    Dim FirstSerial  As Long    'The first day counted
    Dim Counted      As Double  'Business days up to the probe
    Dim Low          As Long    'First day that may be the answer
    Dim High         As Long    'Last day that may be the answer
    Dim MiddleSerial As Long    'Day tested
    Dim OpenDays     As Long    'Weekdays open in a week

'------------------------------------------------------------------------------
' WIDEN PROBE
'------------------------------------------------------------------------------
    'Widen by the weeks that the business days still missing need at least
        FindForward = False
        OpenDays = Calendar.OpenPerWeek()
        Limit = VBA.CLng(Calendar.LastDay())
        If StartSerial >= Limit Then Exit Function
        FirstSerial = StartSerial + 1
        ProbeSerial = StartSerial
        Counted = 0
        Do
            ProbeSerial = ProbeSerial + DAYS_PER_WEEK * (VBA.Int((Needed - Counted - 1) / OpenDays) + 1)
            If ProbeSerial > Limit Then ProbeSerial = Limit
            Counted = Calendar.CountBusinessDays(VBA.CDate(FirstSerial), VBA.CDate(ProbeSerial))
            If Counted >= Needed Then Exit Do
            If ProbeSerial >= Limit Then Exit Function
        Loop

'------------------------------------------------------------------------------
' BISECT RANGE
'------------------------------------------------------------------------------
    'The first day at which the count reaches Needed
        Low = FirstSerial
        High = VBA.CLng(ProbeSerial)
        Do While Low < High
            MiddleSerial = Low + (High - Low) \ 2
            If Calendar.CountBusinessDays(VBA.CDate(FirstSerial), VBA.CDate(MiddleSerial)) >= Needed Then
                High = MiddleSerial
            Else
                Low = MiddleSerial + 1
            End If
        Loop
        FoundSerial = Low
        FindForward = True

End Function

Private Function FindBackward( _
    ByVal Calendar As CJointCalendar, _
    ByVal StartSerial As Long, _
    ByVal Needed As Double, _
    ByRef FoundSerial As Long) As Boolean
'
'------------------------------------------------------------------------------
'                   FIND THE NTH BUSINESS DAY BEFORE A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Finds the last day before StartSerial at which Needed business days
'   have been counted back, StartSerial excluded.
'
' WHY THIS EXISTS
'   CALC-13 step 2, without stepping day by day: a shift of millions of
'   days costs a few counts.
'
' INPUTS
'   Calendar
'     The call's joint calendar, its weekend set.
'
'   StartSerial
'     The start date, as a serial.
'
'   Needed
'     The business days to count back, at least 1.
'
'   FoundSerial (ByRef, output)
'     Assigned on success: the day reached, as a serial.
'
' RETURNS
'   Boolean
'     True with FoundSerial; False when the calendar's first day comes first.
'
' BEHAVIOR
'   Widens a probe by the whole weeks that the missing business days need
'   at least, until it holds Needed business days, then bisects between the
'   probe and the start.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CJointCalendar (FirstDay, OpenPerWeek, CountBusinessDays)
'
' NOTES
'   The count back to a day grows as the day moves back, so the bisection
'   finds the last day it reaches Needed: a business day
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_BusinessDays.FindBackward"

    Dim Limit        As Long    'First day the calendar judges
    Dim ProbeSerial  As Double  'A day far enough back, while widening
    Dim LastSerial   As Long    'The first day counted back
    Dim Counted      As Double  'Business days back to the probe
    Dim Low          As Long    'First day that may be the answer
    Dim High         As Long    'Last day that may be the answer
    Dim MiddleSerial As Long    'Day tested
    Dim OpenDays     As Long    'Weekdays open in a week

'------------------------------------------------------------------------------
' WIDEN PROBE
'------------------------------------------------------------------------------
    'Widen by the weeks that the business days still missing need at least
        FindBackward = False
        OpenDays = Calendar.OpenPerWeek()
        Limit = VBA.CLng(Calendar.FirstDay())
        If StartSerial <= Limit Then Exit Function
        LastSerial = StartSerial - 1
        ProbeSerial = StartSerial
        Counted = 0
        Do
            ProbeSerial = ProbeSerial - DAYS_PER_WEEK * (VBA.Int((Needed - Counted - 1) / OpenDays) + 1)
            If ProbeSerial < Limit Then ProbeSerial = Limit
            Counted = Calendar.CountBusinessDays(VBA.CDate(ProbeSerial), VBA.CDate(LastSerial))
            If Counted >= Needed Then Exit Do
            If ProbeSerial <= Limit Then Exit Function
        Loop

'------------------------------------------------------------------------------
' BISECT RANGE
'------------------------------------------------------------------------------
    'The last day at which the count back reaches Needed
        Low = VBA.CLng(ProbeSerial)
        High = LastSerial
        Do While Low < High
            MiddleSerial = High - (High - Low) \ 2
            If Calendar.CountBusinessDays(VBA.CDate(MiddleSerial), VBA.CDate(LastSerial)) >= Needed Then
                Low = MiddleSerial
            Else
                High = MiddleSerial - 1
            End If
        Loop
        FoundSerial = Low
        FindBackward = True

End Function
