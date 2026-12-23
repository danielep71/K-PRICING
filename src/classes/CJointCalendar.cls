VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CJointCalendar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

'
'------------------------------------------------------------------------------
' CLASS: CJointCalendar
'------------------------------------------------------------------------------
' PURPOSE
'   One joint calendar of one worksheet call: the built-in calendars and user
'   holidays that close a day when any of them closes it, the weekend, and
'   the closed days of the years that the call has asked about.
'
' WHY THIS EXISTS
'   A business-day function reads its Calendar and Opt_Weekend once for the
'   call, then judges every element and every day it walks through by them
'   (CALCULATION_CONTRACTS.md, Business-day contracts). Building a covered
'   year's closed days once per call, and only for the years asked about,
'   keeps a call over many dates from rebuilding the same year. The core
'   holds no state between calls, so the state lives in an instance that the
'   call owns and drops.
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Built in this order by CORE_BusinessDays.TryReadCalendar and the facade:
'     1. TryAddCode and AddHoliday, once per code and user holiday read;
'     2. SetWeekend, once;
'     3. the queries: HasBuiltIn, IsBlank, IsCovered, FirstDay, LastDay,
'        OpenPerWeek, IsWeekend, IsHoliday, HolidayLabel,
'        CountBusinessDays, HolidayName and ListHolidays.
'   The first query sorts the user holidays and removes repeated dates. A
'   covered year's closed days are built the first time a query needs them,
'   and their names the first time HolidayName or ListHolidays needs them.
'
' ERROR POLICY
'   No member raises to its caller: TryAddCode returns False with a
'   condition, and the queries assume the preconditions they name (a covered
'   date, a weekend set). A runtime error in a query is a defect, which the
'   facade contains as #VALUE!.
'
' DEPENDENCIES
'   CORE_Calendars (TryResolveCalendar, TryClosedDays, the coverage years),
'   CORE_Dates.DayOfWeek, CORE_Parse (the window), CORE_Err. No Excel object
'   model. Contracts: CALC-11 to CALC-16 of
'   docs/methodology/CALCULATION_CONTRACTS.md; the calendar and weekend
'   arguments of docs/methodology/DATA_CONTRACT.md
'
' NOTES
'   - Days are held as whole serials (Long), which compare and search
'     exactly; a date-only Date converts to its serial without loss
'   - A covered year keeps two sorted lists: every closed day, for
'     IsHoliday, and the closed days off the weekend, for counting, so that a
'     holiday on the weekend is never subtracted twice
'   - NONE is a code that adds nothing: a calendar of NONE alone is not
'     blank, has no built-in calendar and covers the whole window
'   - The user list takes its place in the order of the calendars at its
'     first holiday, after the codes read before it (CALC-16 step 4)
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The code that closes no day
    Private Const NO_CALENDAR       As String = "NONE"     'Code of the empty calendar

    'The days of a week, Monday first
    Private Const DAYS_PER_WEEK     As Long = 7            'Days in a week

    'The separator of the names of one day (CALC-16 step 4)
    Private Const NAME_SEPARATOR    As String = "; "       'Joins the names of one day

    'The name of a user holiday without a description (CALC-16 step 3)
    Private Const USER_HOLIDAY_NAME As String = "User holiday" 'Name without a description

'------------------------------------------------------------------------------
' PRIVATE VARIABLES
'------------------------------------------------------------------------------
    'The calendars and user holidays read from the argument
    Private mCodes()            As String       'Built-in codes, NONE excluded, each once
    Private mCodeCount          As Long         'Built-in codes held
    Private mNamedNone          As Boolean      'NONE was given
    Private mUserDays()         As Long         'User holidays, as serials
    Private mUserLabels()       As String       'Description of each user holiday
    Private mUserCount          As Long         'User holidays held
    Private mUserSorted         As Boolean      'User holidays sorted and unique
    Private mUserRank           As Long         'Codes held when the first user holiday was read

    'The weekend and the lists that depend on it
    Private mWeekend()          As Boolean      'Closed weekdays, Monday = 1
    Private mOpenPerWeek        As Long         'Weekdays open in a week
    Private mUserOpen()         As Long         'User holidays off the weekend, sorted
    Private mUserOpenCount      As Long         'User holidays off the weekend

    'The closed days of the covered years built so far
    Private mYearsSized         As Boolean      'Year tables sized
    Private mYearBuilt()        As Boolean      'Year built, by year
    Private mYearClosed()       As Variant      'Every closed day of the year, sorted
    Private mYearOpenClosed()   As Variant      'Closed days off the weekend, sorted
    Private mYearNamed()        As Boolean      'Names built, by year
    Private mYearNames()        As Variant      'Name of each closed day of the year


'
'------------------------------------------------------------------------------
'
'                                   BUILDING
'
'------------------------------------------------------------------------------
'

Public Function TryAddCode( _
    ByVal TextIn As String, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                         ADD A CALENDAR CODE OR ALIAS
'------------------------------------------------------------------------------
' PURPOSE
'   Adds the built-in calendar that one code or alias names.
'
' WHY THIS EXISTS
'   A Calendar cell may name a calendar by its code or an alias; joined codes
'   are split by the caller (DATA_CONTRACT.md, Calendar codes).
'
' INPUTS
'   TextIn
'     One code or alias, in any letter case, with blanks around it or not.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or cdCalendarUnknown.
'
' RETURNS
'   Boolean
'     True when TextIn names a calendar; False with cdCalendarUnknown for any
'     other text, empty text included.
'
' BEHAVIOR
'   Resolves the text through CORE_Calendars.TryResolveCalendar. NONE is
'   remembered and adds no calendar; a code already held is not added again.
'
' ERROR POLICY
'   Does not raise. A text that names no calendar is False with a condition.
'
' DEPENDENCIES
'   CORE_Calendars.TryResolveCalendar
'
' NOTES
'   A code given twice counts once (DATA_CONTRACT.md, Calendar argument)
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.TryAddCode"

    Dim Code        As String   'The resolved code
    Dim CodeIndex   As Long     'Code already held

'------------------------------------------------------------------------------
' RESOLVE CODE
'------------------------------------------------------------------------------
    'A text that names no calendar rejects the call
        TryAddCode = False
        If Not CORE_Calendars.TryResolveCalendar(TextIn, Code, Condition) Then Exit Function
        TryAddCode = True

'------------------------------------------------------------------------------
' ADD CODE
'------------------------------------------------------------------------------
    'NONE closes no day: remember only that it was given
        If VBA.StrComp(Code, NO_CALENDAR, vbBinaryCompare) = 0 Then
            mNamedNone = True
            Exit Function
        End If
    'A code already held adds nothing
        For CodeIndex = 1 To mCodeCount
            If VBA.StrComp(mCodes(CodeIndex), Code, vbBinaryCompare) = 0 Then Exit Function
        Next CodeIndex
    'Hold the new code
        mCodeCount = mCodeCount + 1
        ReDim Preserve mCodes(1 To mCodeCount)
        mCodes(mCodeCount) = Code

End Function

Public Sub AddHoliday( _
    ByVal DateIn As Date, _
    ByVal Label As String)
'
'------------------------------------------------------------------------------
'                              ADD A USER HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Adds one user holiday, with its description.
'
' WHY THIS EXISTS
'   A Calendar cell may hold a date, which closes that day (CALC-11 step 2).
'
' INPUTS
'   DateIn
'     The holiday: a date-only Date inside the window, as
'     CORE_Parse.TryParseDateScalar returns it.
'
'   Label
'     Its description, or an empty string.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Appends the day and its description. Repeated dates are removed when the
'   first query sorts the list.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   None
'
' NOTES
'   The list grows by doubling, so that a long list is not copied once per
'   date
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.AddHoliday"

'------------------------------------------------------------------------------
' ADD HOLIDAY
'------------------------------------------------------------------------------
    'Grow the list when it is full; the first holiday places the list among
    'the codes
        If mUserCount = 0 Then
            mUserRank = mCodeCount
            ReDim mUserDays(1 To 16)
            ReDim mUserLabels(1 To 16)
        ElseIf mUserCount = UBound(mUserDays) Then
            ReDim Preserve mUserDays(1 To 2 * mUserCount)
            ReDim Preserve mUserLabels(1 To 2 * mUserCount)
        End If
    'Hold the day and its description
        mUserCount = mUserCount + 1
        mUserDays(mUserCount) = VBA.CLng(DateIn)
        mUserLabels(mUserCount) = Label
        mUserSorted = False

End Sub

Public Sub SetWeekend(ByRef Closed() As Boolean)

'
'------------------------------------------------------------------------------
'                               SET THE WEEKEND
'------------------------------------------------------------------------------
' PURPOSE
'   Sets the weekdays that the weekend closes.
'
' WHY THIS EXISTS
'   One weekend serves the whole joint calendar (CALC-12, Limits).
'
' INPUTS
'   Closed
'     Seven flags, 1 to 7, Monday first: True for a closed weekday, as
'     CORE_BusinessDays.TryParseWeekend returns them. At least one is False.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Copies the flags, counts the open weekdays, and forgets the lists built
'   under an earlier weekend.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   None
'
' NOTES
'   IsHoliday does not depend on the weekend (CALC-11 step 4); the lists
'   that do are rebuilt on demand
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.SetWeekend"

    Dim DayIndex    As Long 'Weekday, Monday = 1

'------------------------------------------------------------------------------
' SET WEEKEND
'------------------------------------------------------------------------------
    'Copy the flags and count the open weekdays
        ReDim mWeekend(1 To DAYS_PER_WEEK)
        mOpenPerWeek = 0
        For DayIndex = 1 To DAYS_PER_WEEK
            mWeekend(DayIndex) = Closed(DayIndex)
            If Not Closed(DayIndex) Then mOpenPerWeek = mOpenPerWeek + 1
        Next DayIndex
    'Forget the lists that depend on the weekend
        mUserOpenCount = -1
        mYearsSized = False

End Sub

'
'------------------------------------------------------------------------------
'
'                                   QUERIES
'
'------------------------------------------------------------------------------
'

Public Function IsBlank() As Boolean

'
'------------------------------------------------------------------------------
'                      TEST WHETHER THE CALENDAR IS BLANK
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the argument named no calendar and no date.
'
' WHY THIS EXISTS
'   A list with no code and no date is SETTING_BLANK, so that a blank
'   reference is never read as a calendar without holidays
'   (DATA_CONTRACT.md, Calendar argument).
'
' INPUTS
'   None
'
' RETURNS
'   Boolean
'     True when no code, NONE included, and no user holiday was added.
'
' BEHAVIOR
'   Reads the counts.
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
' RETURN VALUE
'------------------------------------------------------------------------------
    'Nothing was named
        IsBlank = (mCodeCount = 0 And mUserCount = 0 And Not mNamedNone)

End Function

Public Function HasBuiltIn() As Boolean

'
'------------------------------------------------------------------------------
'                  TEST WHETHER A BUILT-IN CALENDAR IS JOINED
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the joint calendar holds a built-in calendar other than
'   NONE.
'
' WHY THIS EXISTS
'   Only a built-in calendar limits the dates a call may judge to its
'   coverage; a user list and NONE cover the whole window.
'
' INPUTS
'   None
'
' RETURNS
'   Boolean
'     True when at least one code other than NONE was added.
'
' BEHAVIOR
'   Reads the count of codes.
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
' RETURN VALUE
'------------------------------------------------------------------------------
    'A code other than NONE was added
        HasBuiltIn = (mCodeCount > 0)

End Function

Public Function FirstDay() As Date

'
'------------------------------------------------------------------------------
'                         RETURN THE FIRST JUDGED DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the first day that the joint calendar can judge.
'
' WHY THIS EXISTS
'   A backward walk stops at the first day that leaves the window or the
'   coverage, whichever it meets first (Business-day contracts, Walks).
'
' INPUTS
'   None
'
' RETURNS
'   Date
'     1 January of the first covered year when a built-in calendar is
'     joined, otherwise the first day of the window, 1900-03-01.
'
' BEHAVIOR
'   The coverage lies inside the window, so with a built-in calendar it is
'   met first.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CORE_Calendars.COVERAGE_FIRST_YEAR, CORE_Parse.WINDOW_MIN_SERIAL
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
    Const PROC_NAME     As String = "CJointCalendar.FirstDay"

    Dim WindowSerial    As Double   'The window's bound, as a serial

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The coverage when it applies, otherwise the window
        If mCodeCount > 0 Then
            FirstDay = VBA.DateSerial(CORE_Calendars.COVERAGE_FIRST_YEAR, 1, 1)
        Else
            WindowSerial = CORE_Parse.WINDOW_MIN_SERIAL
            FirstDay = VBA.CDate(WindowSerial)
        End If

End Function

Public Function LastDay() As Date

'
'------------------------------------------------------------------------------
'                          RETURN THE LAST JUDGED DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the last day that the joint calendar can judge.
'
' WHY THIS EXISTS
'   A forward walk stops at the first day that leaves the window or the
'   coverage, whichever it meets first (Business-day contracts, Walks).
'
' INPUTS
'   None
'
' RETURNS
'   Date
'     31 December of the last covered year when a built-in calendar is
'     joined, otherwise the last day of the window, 9999-12-31.
'
' BEHAVIOR
'   The coverage lies inside the window, so with a built-in calendar it is
'   met first.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CORE_Calendars.COVERAGE_LAST_YEAR, CORE_Parse.WINDOW_MAX_SERIAL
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
    Const PROC_NAME     As String = "CJointCalendar.LastDay"

    Dim WindowSerial    As Double   'The window's bound, as a serial

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The coverage when it applies, otherwise the window
        If mCodeCount > 0 Then
            LastDay = VBA.DateSerial(CORE_Calendars.COVERAGE_LAST_YEAR, 12, 31)
        Else
            WindowSerial = CORE_Parse.WINDOW_MAX_SERIAL
            LastDay = VBA.CDate(WindowSerial)
        End If

End Function

Public Function OpenPerWeek() As Long

'
'------------------------------------------------------------------------------
'                      COUNT THE OPEN WEEKDAYS OF A WEEK
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of weekdays that the weekend leaves open.
'
' WHY THIS EXISTS
'   A walk of n business days needs at least n divided by this many weeks,
'   which bounds how far a shift must look.
'
' INPUTS
'   None
'
' RETURNS
'   Long
'     1 to 7: WEEKEND_NO_BUSINESS_DAY keeps a weekend from closing every day.
'
' BEHAVIOR
'   Reads the count that SetWeekend made.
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
' RETURN VALUE
'------------------------------------------------------------------------------
    'The count of the weekend set
        OpenPerWeek = mOpenPerWeek

End Function

Public Function IsCovered(ByVal DateIn As Date) As Boolean

'
'------------------------------------------------------------------------------
'                        TEST WHETHER A DATE IS COVERED
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether every built-in calendar of the joint calendar covers a
'   date.
'
' WHY THIS EXISTS
'   A date outside a built-in calendar's coverage is CALENDAR_COVERAGE for
'   its element, even when the answer would not need the calendar
'   (Business-day contracts, Coverage).
'
' INPUTS
'   DateIn
'     A date inside the window.
'
' RETURNS
'   Boolean
'     True when no built-in calendar is joined, or the date lies from
'     FirstDay to LastDay.
'
' BEHAVIOR
'   Compares the date with the coverage.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   FirstDay, LastDay
'
' NOTES
'   Every built-in calendar covers the same years
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'A user list and NONE cover the window
        If mCodeCount = 0 Then
            IsCovered = True
        Else
            IsCovered = (DateIn >= FirstDay() And DateIn <= LastDay())
        End If

End Function

Public Function IsWeekend(ByVal DateIn As Date) As Boolean

'
'------------------------------------------------------------------------------
'                    TEST WHETHER A DATE IS ON THE WEEKEND
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the weekend closes a date's weekday.
'
' WHY THIS EXISTS
'   CALC-12 step 1, and the walks of CALC-13 and CALC-14.
'
' INPUTS
'   DateIn
'     A date inside the window. SetWeekend has run.
'
' RETURNS
'   Boolean
'     True when the date's weekday is closed.
'
' BEHAVIOR
'   Looks up the Monday-based weekday in the weekend flags.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CORE_Dates.DayOfWeek
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The flag of the date's weekday
        IsWeekend = mWeekend(CORE_Dates.DayOfWeek(DateIn, True))

End Function

Public Function IsHoliday(ByVal DateIn As Date) As Boolean

'
'------------------------------------------------------------------------------
'                       TEST WHETHER A DATE IS A HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a built-in calendar or a user holiday closes a date.
'
' WHY THIS EXISTS
'   CALC-11 steps 1 to 5: a joint calendar closes a day when any of its
'   calendars or lists closes it, whatever the weekend.
'
' INPUTS
'   DateIn
'     A covered date inside the window (IsCovered is True).
'
' RETURNS
'   Boolean
'     True when the date is a holiday of the joint calendar.
'
' BEHAVIOR
'   With a built-in calendar, searches the closed days of the date's year,
'   building them the first time; otherwise searches the user holidays.
'
' ERROR POLICY
'   None. A date outside the coverage is a precondition failure, checked by
'   the caller with IsCovered.
'
' DEPENDENCIES
'   PrepareUserDays, BuildYear, CountBetween
'
' NOTES
'   Under NONE alone nothing is closed
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.IsHoliday"

    Dim Serial      As Long     'The date as a serial
    Dim YearIn      As Long     'The date's year
    Dim Days()      As Long     'Closed days of the year

'------------------------------------------------------------------------------
' SEARCH DAYS
'------------------------------------------------------------------------------
    'Prepare the user holidays once
        PrepareUserDays
        Serial = VBA.CLng(DateIn)
    'A built-in calendar: the closed days of the year, built once
        If mCodeCount > 0 Then
            YearIn = VBA.Year(DateIn)
            BuildYear YearIn
            IsHoliday = False
            If VBA.IsArray(mYearClosed(YearIn)) Then
                Days = mYearClosed(YearIn)
                IsHoliday = (CountBetween(Days, UBound(Days), Serial, Serial) > 0)
            End If
    'A user list alone: the user holidays
        Else
            IsHoliday = (CountBetween(mUserDays, mUserCount, Serial, Serial) > 0)
        End If

End Function

Public Function HolidayLabel(ByVal DateIn As Date) As String

'
'------------------------------------------------------------------------------
'                   RETURN THE DESCRIPTION OF A USER HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the description that the Calendar argument gave a user holiday.
'
' WHY THIS EXISTS
'   A user holiday's description is its name (CALC-16), and a date given
'   twice keeps the description of its first row.
'
' INPUTS
'   DateIn
'     A date inside the window.
'
' RETURNS
'   String
'     The description of the first row that named the date, or an empty
'     string when no row named it or its row had none.
'
' BEHAVIOR
'   Searches the sorted user holidays.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   PrepareUserDays, FindDay
'
' NOTES
'   The names of the built-in calendars come from CORE_Calendars
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.HolidayLabel"

    Dim Position    As Long 'Position of the date, 0 when absent

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The description of the date, when a row named it
        PrepareUserDays
        HolidayLabel = vbNullString
        Position = FindDay(mUserDays, mUserCount, VBA.CLng(DateIn))
        If Position > 0 Then HolidayLabel = mUserLabels(Position)

End Function

Public Function CountBusinessDays( _
    ByVal FromDay As Date, _
    ByVal ToDay As Date) As Long
'
'------------------------------------------------------------------------------
'                   COUNT THE BUSINESS DAYS OF A DATE RANGE
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the business days from one date to another, both included.
'
' WHY THIS EXISTS
'   CALC-13 and CALC-14 are both counts of business days over a run of
'   dates; counting by whole weeks and holiday lists, rather than day by
'   day, keeps a long shift as fast as a short one.
'
' INPUTS
'   FromDay
'     The first date counted, covered and inside the window.
'
'   ToDay
'     The last date counted, covered and inside the window.
'
' RETURNS
'   Long
'     The days from FromDay to ToDay that are neither on the weekend nor a
'     holiday; 0 when ToDay is before FromDay.
'
' BEHAVIOR
'   Counts the open weekdays of the whole weeks and of the days left over,
'   then subtracts the holidays that fall on an open weekday, year by year
'   for a built-in calendar.
'
' ERROR POLICY
'   None. The dates are preconditions, checked by the caller.
'
' DEPENDENCIES
'   PrepareUserDays, PrepareUserOpen, BuildYear, CountBetween, IsWeekend
'
' NOTES
'   SetWeekend has run
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.CountBusinessDays"

    Dim FromSerial  As Long     'First day, as a serial
    Dim ToSerial    As Long     'Last day, as a serial
    Dim Weeks       As Long     'Whole weeks in the range
    Dim Serial      As Long     'Day left over
    Dim Total       As Long     'Open weekdays, less holidays
    Dim YearIn      As Long     'Year of the range
    Dim Days()      As Long     'Closed days off the weekend of a year

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'An empty range holds no day
        CountBusinessDays = 0
        FromSerial = VBA.CLng(FromDay)
        ToSerial = VBA.CLng(ToDay)
        If ToSerial < FromSerial Then Exit Function

'------------------------------------------------------------------------------
' COUNT WEEKDAYS
'------------------------------------------------------------------------------
    'Each whole week holds the same open weekdays
        Weeks = (ToSerial - FromSerial + 1) \ DAYS_PER_WEEK
        Total = Weeks * mOpenPerWeek
    'The days after the whole weeks, one by one
        For Serial = FromSerial + Weeks * DAYS_PER_WEEK To ToSerial
            If Not IsWeekend(VBA.CDate(Serial)) Then Total = Total + 1
        Next Serial

'------------------------------------------------------------------------------
' SUBTRACT HOLIDAYS
'------------------------------------------------------------------------------
    'A built-in calendar: the closed days off the weekend, year by year
        PrepareUserDays
        If mCodeCount > 0 Then
            For YearIn = VBA.Year(FromDay) To VBA.Year(ToDay)
                BuildYear YearIn
                If VBA.IsArray(mYearOpenClosed(YearIn)) Then
                    Days = mYearOpenClosed(YearIn)
                    Total = Total - CountBetween(Days, UBound(Days), FromSerial, ToSerial)
                End If
            Next YearIn
    'A user list alone: the user holidays off the weekend
        Else
            PrepareUserOpen
            Total = Total - CountBetween(mUserOpen, mUserOpenCount, FromSerial, ToSerial)
        End If
        CountBusinessDays = Total

End Function

Public Function HolidayName(ByVal DateIn As Date) As String

'
'------------------------------------------------------------------------------
'                          NAME THE HOLIDAY ON A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of the holiday on a date, joined over the calendars
'   of the joint calendar that close it.
'
' WHY THIS EXISTS
'   CALC-16 steps 3 and 4: KPR_Dates_HolidayName returns a built-in
'   holiday's name, a user holiday's description or User holiday, and joins
'   the different names of several calendars with "; ", in the order the
'   calendars are given.
'
' INPUTS
'   DateIn
'     A covered date inside the window (IsCovered is True).
'
' RETURNS
'   String
'     The joined names, or an empty string when the joint calendar does not
'     close DateIn.
'
' BEHAVIOR
'   With a built-in calendar, looks the date up in the named closed days of
'   its year, building them the first time; otherwise in the user holidays.
'
' ERROR POLICY
'   None. A date outside the coverage is a precondition failure, checked by
'   the caller with IsCovered.
'
' DEPENDENCIES
'   PrepareUserDays, BuildNames, FindDay, UserName
'
' NOTES
'   A weekend day that no calendar closes has no name: membership does not
'   depend on the weekend (CALC-11 step 4)
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.HolidayName"

    Dim YearIn      As Long     'The date's year
    Dim Days()      As Long     'Closed days of the year
    Dim NameList()  As String   'Their names
    Dim Position    As Long     'Position of the date, 0 when absent

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Prepare the user holidays once
        PrepareUserDays
        HolidayName = vbNullString
    'A built-in calendar: the named closed days of the year, built once
        If mCodeCount > 0 Then
            YearIn = VBA.Year(DateIn)
            BuildNames YearIn
            If VBA.IsArray(mYearClosed(YearIn)) Then
                Days = mYearClosed(YearIn)
                NameList = mYearNames(YearIn)
                Position = FindDay(Days, UBound(Days), VBA.CLng(DateIn))
                If Position > 0 Then HolidayName = NameList(Position)
            End If
    'A user list alone: the user holidays
        Else
            Position = FindDay(mUserDays, mUserCount, VBA.CLng(DateIn))
            If Position > 0 Then HolidayName = UserName(Position)
        End If

End Function

Public Function ListHolidays( _
    ByVal FromDate As Date, _
    ByVal ToDate As Date, _
    ByRef Dates() As Date, _
    ByRef NameList() As String) As Long
'
'------------------------------------------------------------------------------
'                     LIST THE HOLIDAYS BETWEEN TWO DATES
'------------------------------------------------------------------------------
' PURPOSE
'   Lists, in ascending order, the days from one date to another that the
'   joint calendar closes, with their names.
'
' WHY THIS EXISTS
'   CALC-16 step 5: KPR_Dates_Holidays returns every date from StartDate to
'   EndDate, both included, that CALC-11 closes, with its name; a weekend
'   day is listed only when it is a holiday.
'
' INPUTS
'   FromDate
'     The first day, covered and inside the window.
'
'   ToDate
'     The last day, covered and inside the window.
'
'   Dates (ByRef, output)
'     Assigned when the result is not 0: a new array (1 To count) of the
'     holidays, each once, in ascending order.
'
'   NameList (ByRef, output)
'     Assigned when the result is not 0: a new array (1 To count), the name
'     of each holiday, as HolidayName returns it.
'
' RETURNS
'   Long
'     The number of holidays listed: 0 when ToDate is before FromDate or no
'     day between them is closed.
'
' BEHAVIOR
'   With a built-in calendar, counts the closed days of each year of the
'   range, then copies them with their names; otherwise copies the user
'   holidays of the range.
'
' ERROR POLICY
'   None. A date outside the coverage is a precondition failure, checked by
'   the caller with IsCovered; the coverage is one run of years, so the two
'   ends cover every day between them.
'
' DEPENDENCIES
'   PrepareUserDays, BuildNames, CountBetween, UserName,
'   CORE_BusinessDays.LowerBound
'
' NOTES
'   The count is taken before any array is sized, so that the caller can
'   refuse a list too long to return
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.ListHolidays"

    Dim FromSerial  As Long     'FromDate, as a serial
    Dim ToSerial    As Long     'ToDate, as a serial
    Dim YearIn      As Long     'Year being counted or copied
    Dim Days()      As Long     'Closed days of the year
    Dim DayNames()  As String   'Their names
    Dim Total       As Long     'Holidays in the range
    Dim Copied      As Long     'Holidays copied
    Dim First       As Long     'First position inside the range
    Dim Position    As Long     'Position being copied
    Dim DaySerial   As Long     'Day being copied, as a serial

'------------------------------------------------------------------------------
' COUNT HOLIDAYS
'------------------------------------------------------------------------------
    'An empty range lists nothing
        PrepareUserDays
        ListHolidays = 0
        FromSerial = VBA.CLng(FromDate)
        ToSerial = VBA.CLng(ToDate)
        If ToSerial < FromSerial Then Exit Function
    'A built-in calendar: the closed days of each year, built once
        Total = 0
        If mCodeCount > 0 Then
            For YearIn = VBA.Year(FromDate) To VBA.Year(ToDate)
                BuildNames YearIn
                If VBA.IsArray(mYearClosed(YearIn)) Then
                    Days = mYearClosed(YearIn)
                    Total = Total + CountBetween(Days, UBound(Days), FromSerial, ToSerial)
                End If
            Next YearIn
    'A user list alone: the user holidays
        Else
            Total = CountBetween(mUserDays, mUserCount, FromSerial, ToSerial)
        End If
        If Total = 0 Then Exit Function

'------------------------------------------------------------------------------
' COPY HOLIDAYS
'------------------------------------------------------------------------------
    'Size the lists once
        ReDim Dates(1 To Total)
        ReDim NameList(1 To Total)
        Copied = 0
    'A built-in calendar: the named closed days of each year in the range
        If mCodeCount > 0 Then
            For YearIn = VBA.Year(FromDate) To VBA.Year(ToDate)
                If VBA.IsArray(mYearClosed(YearIn)) Then
                    Days = mYearClosed(YearIn)
                    DayNames = mYearNames(YearIn)
                    First = CORE_BusinessDays.LowerBound(Days, UBound(Days), FromSerial)
                    For Position = First To UBound(Days)
                        DaySerial = Days(Position)
                        If DaySerial > ToSerial Then Exit For
                        Copied = Copied + 1
                        Dates(Copied) = VBA.CDate(DaySerial)
                        NameList(Copied) = DayNames(Position)
                    Next Position
                End If
            Next YearIn
    'A user list alone: the user holidays in the range
        Else
            First = CORE_BusinessDays.LowerBound(mUserDays, mUserCount, FromSerial)
            For Position = First To First + Total - 1
                DaySerial = mUserDays(Position)
                Copied = Copied + 1
                Dates(Copied) = VBA.CDate(DaySerial)
                NameList(Copied) = UserName(Position)
            Next Position
        End If
        ListHolidays = Total

End Function

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub PrepareUserDays()

'
'------------------------------------------------------------------------------
'                         SORT THE USER HOLIDAYS ONCE
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts the user holidays and keeps each date once, with the description
'   of its first row.
'
' WHY THIS EXISTS
'   A user list may hold a date twice and in any order; membership and
'   counts search a sorted list of distinct days.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs once until a holiday is added: sorts the days with their
'   descriptions, keeping equal dates in row order, then keeps the first of
'   each run of equal dates.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CORE_BusinessDays.SortSerials
'
' NOTES
'   A date given twice counts once (DATA_CONTRACT.md, Calendar argument)
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.PrepareUserDays"

    Dim Source      As Long 'Day being kept or dropped
    Dim Kept        As Long 'Days kept

'------------------------------------------------------------------------------
' SORT DAYS
'------------------------------------------------------------------------------
    'Sort once, keeping the rows' order among equal dates
        If mUserSorted Then Exit Sub
        mUserSorted = True
        If mUserCount = 0 Then Exit Sub
        CORE_BusinessDays.SortSerials mUserDays, mUserLabels, mUserCount
    'Keep the first row of each date
        Kept = 1
        For Source = 2 To mUserCount
            If mUserDays(Source) <> mUserDays(Kept) Then
                Kept = Kept + 1
                mUserDays(Kept) = mUserDays(Source)
                mUserLabels(Kept) = mUserLabels(Source)
            End If
        Next Source
        mUserCount = Kept

End Sub

Private Sub PrepareUserOpen()

'
'------------------------------------------------------------------------------
'                    LIST THE USER HOLIDAYS OFF THE WEEKEND
'------------------------------------------------------------------------------
' PURPOSE
'   Lists, once per weekend, the user holidays that fall on an open weekday.
'
' WHY THIS EXISTS
'   A count of business days subtracts only the holidays that the weekend
'   has not already closed.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs once after each SetWeekend: keeps, in order, the sorted user
'   holidays whose weekday is open.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   PrepareUserDays, IsWeekend
'
' NOTES
'   Used only when no built-in calendar is joined; with one, BuildYear merges
'   the user holidays into each year's lists
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.PrepareUserOpen"

    Dim Source      As Long 'User holiday being tested
    Dim DaySerial   As Long 'Its day, as a serial

'------------------------------------------------------------------------------
' LIST DAYS
'------------------------------------------------------------------------------
    'Build the list once per weekend
        If mUserOpenCount >= 0 Then Exit Sub
        PrepareUserDays
        mUserOpenCount = 0
        If mUserCount = 0 Then Exit Sub
        ReDim mUserOpen(1 To mUserCount)
        For Source = 1 To mUserCount
            DaySerial = mUserDays(Source)
            If Not IsWeekend(VBA.CDate(DaySerial)) Then
                mUserOpenCount = mUserOpenCount + 1
                mUserOpen(mUserOpenCount) = mUserDays(Source)
            End If
        Next Source

End Sub

Private Sub BuildYear(ByVal YearIn As Long)

'
'------------------------------------------------------------------------------
'                       BUILD THE CLOSED DAYS OF A YEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Builds, once, the closed days of a covered year: the days that any
'   built-in calendar closes and the user holidays of that year, in two
'   sorted lists, all days and the days off the weekend.
'
' WHY THIS EXISTS
'   A call over many dates of one year must not rebuild the year for each
'   date, and a walk needs only the years it crosses.
'
' INPUTS
'   YearIn
'     A covered year. Called only when a built-in calendar is joined.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sizes the year tables on first use, then for a year not yet built:
'   collects each calendar's closed days and the user holidays of the year,
'   sorts them, keeps each day once, and splits off the days on the weekend.
'   An empty list is stored as Empty.
'
' ERROR POLICY
'   None. A year inside the coverage always lists; a calendar that did not
'   would add no day.
'
' DEPENDENCIES
'   CORE_Calendars.TryClosedDays, CORE_BusinessDays.SortUniqueSerials,
'   AppendSerial, IsWeekend
'
' NOTES
'   A covered year's lists are built under the weekend in force; SetWeekend
'   forgets them
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.BuildYear"

    Dim CodeIndex   As Long         'Built-in calendar being added
    Dim Dates()     As Date         'Closed days of one calendar
    Dim DayNames()  As String       'Their names, not used here
    Dim Count       As Long         'Closed days of one calendar
    Dim Condition   As KPRCondition 'Condition of a failed list
    Dim Closed()    As Long         'Every closed day of the year
    Dim ClosedCount As Long         'Closed days held
    Dim OpenDays()  As Long         'Closed days off the weekend
    Dim OpenCount   As Long         'Closed days off the weekend held
    Dim DayIndex    As Long         'Day being added or tested
    Dim YearStart   As Long         'First day of the year, as a serial
    Dim YearEnd     As Long         'Last day of the year, as a serial
    Dim DaySerial   As Long         'Day being tested, as a serial

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Size the year tables on first use, and build a year once
        If Not mYearsSized Then
            ReDim mYearBuilt(CORE_Calendars.COVERAGE_FIRST_YEAR To CORE_Calendars.COVERAGE_LAST_YEAR)
            ReDim mYearClosed(CORE_Calendars.COVERAGE_FIRST_YEAR To CORE_Calendars.COVERAGE_LAST_YEAR)
            ReDim mYearOpenClosed(CORE_Calendars.COVERAGE_FIRST_YEAR To CORE_Calendars.COVERAGE_LAST_YEAR)
            ReDim mYearNamed(CORE_Calendars.COVERAGE_FIRST_YEAR To CORE_Calendars.COVERAGE_LAST_YEAR)
            ReDim mYearNames(CORE_Calendars.COVERAGE_FIRST_YEAR To CORE_Calendars.COVERAGE_LAST_YEAR)
            mYearsSized = True
        End If
        If mYearBuilt(YearIn) Then Exit Sub
        mYearBuilt(YearIn) = True

'------------------------------------------------------------------------------
' COLLECT DAYS
'------------------------------------------------------------------------------
    'The closed days of each built-in calendar
        ClosedCount = 0
        ReDim Closed(1 To 64)
        For CodeIndex = 1 To mCodeCount
            If CORE_Calendars.TryClosedDays(mCodes(CodeIndex), YearIn, Dates, DayNames, Count, Condition) Then
                For DayIndex = 1 To Count
                    AppendSerial Closed, ClosedCount, VBA.CLng(Dates(DayIndex))
                Next DayIndex
            End If
        Next CodeIndex
    'The user holidays of the year
        YearStart = VBA.CLng(VBA.DateSerial(YearIn, 1, 1))
        YearEnd = VBA.CLng(VBA.DateSerial(YearIn, 12, 31))
        For DayIndex = 1 To mUserCount
            If mUserDays(DayIndex) >= YearStart And mUserDays(DayIndex) <= YearEnd Then
                AppendSerial Closed, ClosedCount, mUserDays(DayIndex)
            End If
        Next DayIndex

'------------------------------------------------------------------------------
' STORE LISTS
'------------------------------------------------------------------------------
    'Sort, keep each day once, and split off the days on the weekend
        mYearClosed(YearIn) = Empty
        mYearOpenClosed(YearIn) = Empty
        If ClosedCount = 0 Then Exit Sub
        ClosedCount = CORE_BusinessDays.SortUniqueSerials(Closed, ClosedCount)
        ReDim Preserve Closed(1 To ClosedCount)
        mYearClosed(YearIn) = Closed
        OpenCount = 0
        ReDim OpenDays(1 To ClosedCount)
        For DayIndex = 1 To ClosedCount
            DaySerial = Closed(DayIndex)
            If Not IsWeekend(VBA.CDate(DaySerial)) Then
                OpenCount = OpenCount + 1
                OpenDays(OpenCount) = Closed(DayIndex)
            End If
        Next DayIndex
        If OpenCount > 0 Then
            ReDim Preserve OpenDays(1 To OpenCount)
            mYearOpenClosed(YearIn) = OpenDays
        End If

End Sub

Private Sub BuildNames(ByVal YearIn As Long)

'
'------------------------------------------------------------------------------
'                    NAME THE CLOSED DAYS OF A COVERED YEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the name of each closed day of a covered year, aligned with the
'   closed days that BuildYear lists.
'
' WHY THIS EXISTS
'   CALC-16 steps 3 to 5: a day closed by several calendars has their
'   different names joined with "; ", in the order the calendars are given.
'   Only the listing functions need names, so the business-day functions
'   never pay for them.
'
' INPUTS
'   YearIn
'     A year of the coverage, with a built-in calendar held.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds the year's closed days, then, once per year, visits the
'   calendars in the order given: each built-in calendar's named days from
'   CORE_Calendars.TryClosedDays, and the user list at the place of its
'   first holiday. Each name is added to its day once.
'
' ERROR POLICY
'   None. A covered year lists every built-in calendar.
'
' DEPENDENCIES
'   BuildYear, AddName, UserName, FindDay, CORE_Calendars.TryClosedDays
'
' NOTES
'   Names are joined with vbNullChar while they are built, so that a name
'   that holds "; " is never mistaken for two; the separator becomes "; "
'   at the end
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.BuildNames"

    Dim Days()      As Long         'Closed days of the year
    Dim Count       As Long         'Closed days of the year
    Dim NameList()  As String       'Name of each closed day
    Dim Slot        As Long         'Place in the order the calendars are given
    Dim Dates()     As Date         'Closed days of one built-in calendar
    Dim DayNames()  As String       'Their names
    Dim DayCount    As Long         'Closed days of one built-in calendar
    Dim Condition   As KPRCondition 'Condition of a failed list
    Dim DayIndex    As Long         'Day being named
    Dim YearStart   As Long         'First day of the year, as a serial
    Dim YearEnd     As Long         'Last day of the year, as a serial

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Build the closed days first, and the names once per year
        BuildYear YearIn
        If mYearNamed(YearIn) Then Exit Sub
        mYearNamed(YearIn) = True
        mYearNames(YearIn) = Empty
        If Not VBA.IsArray(mYearClosed(YearIn)) Then Exit Sub
        Days = mYearClosed(YearIn)
        Count = UBound(Days)
        ReDim NameList(1 To Count)
        YearStart = VBA.CLng(VBA.DateSerial(YearIn, 1, 1))
        YearEnd = VBA.CLng(VBA.DateSerial(YearIn, 12, 31))

'------------------------------------------------------------------------------
' NAME DAYS
'------------------------------------------------------------------------------
    'Visit the calendars in the order given: the user list after the codes
    'read before its first holiday
        For Slot = 1 To mCodeCount + 1
            If mUserCount > 0 And Slot = mUserRank + 1 Then
                For DayIndex = CORE_BusinessDays.LowerBound(mUserDays, mUserCount, YearStart) To mUserCount
                    If mUserDays(DayIndex) > YearEnd Then Exit For
                    AddName NameList, FindDay(Days, Count, mUserDays(DayIndex)), UserName(DayIndex)
                Next DayIndex
            End If
            If Slot <= mCodeCount Then
                If CORE_Calendars.TryClosedDays(mCodes(Slot), YearIn, Dates, DayNames, DayCount, _
                    Condition) Then
                    For DayIndex = 1 To DayCount
                        AddName NameList, FindDay(Days, Count, VBA.CLng(Dates(DayIndex))), _
                            DayNames(DayIndex)
                    Next DayIndex
                End If
            End If
        Next Slot
    'Join the names with the separator of the contract
        For DayIndex = 1 To Count
            NameList(DayIndex) = VBA.Replace(NameList(DayIndex), vbNullChar, NAME_SEPARATOR, 1, -1, _
                vbBinaryCompare)
        Next DayIndex
        mYearNames(YearIn) = NameList

End Sub

Private Sub AddName( _
    ByRef NameList() As String, _
    ByVal Position As Long, _
    ByVal NameIn As String)
'
'------------------------------------------------------------------------------
'                          ADD A NAME TO A CLOSED DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Appends a name to the names of one closed day, unless the day already
'   has it.
'
' WHY THIS EXISTS
'   CALC-16 step 4: a day closed by several calendars lists their
'   different names once each.
'
' INPUTS
'   NameList
'     The names of the year's closed days, joined with vbNullChar.
'
'   Position
'     The day's position in the year's closed days, 0 when absent.
'
'   NameIn
'     The name to add.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the name of a day with none, or appends it after vbNullChar when
'   the day does not hold it already.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   None
'
' NOTES
'   The names of a day are joined with vbNullChar until BuildNames replaces
'   it, so that each name is compared whole
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.AddName"

'------------------------------------------------------------------------------
' ADD NAME
'------------------------------------------------------------------------------
    'A day not held, or a name the day already has, adds nothing
        If Position <= 0 Then Exit Sub
        If VBA.Len(NameList(Position)) = 0 Then
            NameList(Position) = NameIn
        ElseIf VBA.InStr(1, vbNullChar & NameList(Position) & vbNullChar, _
            vbNullChar & NameIn & vbNullChar, vbBinaryCompare) = 0 Then
            NameList(Position) = NameList(Position) & vbNullChar & NameIn
        End If

End Sub

Private Function UserName(ByVal Position As Long) As String

'
'------------------------------------------------------------------------------
'                             NAME A USER HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name of a sorted user holiday: its description, or
'   User holiday when it has none.
'
' WHY THIS EXISTS
'   CALC-16 step 3: a user holiday is named by its description, and one
'   without a description by User holiday.
'
' INPUTS
'   Position
'     The position of the holiday in the sorted user list.
'
' RETURNS
'   String
'     The description of the first row that named the date, or
'     USER_HOLIDAY_NAME.
'
' BEHAVIOR
'   Returns the description when it is not empty.
'
' ERROR POLICY
'   None. Position is a precondition, checked by the caller.
'
' DEPENDENCIES
'   None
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
    Const PROC_NAME     As String = "CJointCalendar.UserName"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The description, or the name of a user holiday without one
        If VBA.Len(mUserLabels(Position)) = 0 Then
            UserName = USER_HOLIDAY_NAME
        Else
            UserName = mUserLabels(Position)
        End If

End Function

Private Sub AppendSerial( _
    ByRef Days() As Long, _
    ByRef Count As Long, _
    ByVal Serial As Long)
'
'------------------------------------------------------------------------------
'                            APPEND A DAY TO A LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Appends a serial to a list, doubling the list when it is full.
'
' WHY THIS EXISTS
'   A year collects the days of several calendars and of the user list
'   before it knows how many there are.
'
' INPUTS
'   Days
'     The list, sized from 1 with at least one position.
'
'   Count
'     The days held; increased by one.
'
'   Serial
'     The day to append.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Doubles the list when Count has reached its size, then stores the day.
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
    Const PROC_NAME     As String = "CJointCalendar.AppendSerial"

'------------------------------------------------------------------------------
' APPEND DAY
'------------------------------------------------------------------------------
    'Grow the list when it is full, then hold the day
        If Count = UBound(Days) Then
            ReDim Preserve Days(1 To 2 * Count)
        End If
        Count = Count + 1
        Days(Count) = Serial

End Sub

Private Function FindDay( _
    ByRef Days() As Long, _
    ByVal Count As Long, _
    ByVal Serial As Long) As Long
'
'------------------------------------------------------------------------------
'                         FIND A DAY IN A SORTED LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of a serial in the first Count days of a sorted
'   list of distinct days.
'
' WHY THIS EXISTS
'   The description of a user holiday is found by its date.
'
' INPUTS
'   Days
'     The sorted days.
'
'   Count
'     The days searched, from position 1.
'
'   Serial
'     The day sought.
'
' RETURNS
'   Long
'     The position, or 0 when the list does not hold the serial.
'
' BEHAVIOR
'   Finds the first day not before the serial by bisection, then compares.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CORE_BusinessDays.LowerBound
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
    Const PROC_NAME     As String = "CJointCalendar.FindDay"

    Dim Position    As Long 'First day not before the serial

'------------------------------------------------------------------------------
' SEARCH LIST
'------------------------------------------------------------------------------
    'The first day not before the serial is the serial when it is held
        FindDay = 0
        Position = CORE_BusinessDays.LowerBound(Days, Count, Serial)
        If Position <= Count Then
            If Days(Position) = Serial Then FindDay = Position
        End If

End Function

Private Function CountBetween( _
    ByRef Days() As Long, _
    ByVal Count As Long, _
    ByVal FromSerial As Long, _
    ByVal ToSerial As Long) As Long
'
'------------------------------------------------------------------------------
'                     COUNT THE DAYS OF A LIST IN A RANGE
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the days of the first Count days of a sorted list of distinct
'   days that lie from FromSerial to ToSerial, both included.
'
' WHY THIS EXISTS
'   Membership is a count over a range of one day, and a count of business
'   days subtracts the holidays of a range.
'
' INPUTS
'   Days
'     The sorted days.
'
'   Count
'     The days searched, from position 1.
'
'   FromSerial
'     The first day of the range.
'
'   ToSerial
'     The last day of the range.
'
' RETURNS
'   Long
'     The count, 0 for an empty list or range.
'
' BEHAVIOR
'   Subtracts the position of the first day not before FromSerial from the
'   position of the first day after ToSerial.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   CORE_BusinessDays.LowerBound
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The days before the range's end, less the days before its start
        CountBetween = 0
        If Count <= 0 Or ToSerial < FromSerial Then Exit Function
        CountBetween = CORE_BusinessDays.LowerBound(Days, Count, ToSerial + 1) - _
            CORE_BusinessDays.LowerBound(Days, Count, FromSerial)

End Function

Private Sub Class_Initialize()

'
'------------------------------------------------------------------------------
'                           START AN EMPTY CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Starts with no code, no user holiday and the default weekend, Saturday
'   and Sunday.
'
' WHY THIS EXISTS
'   Opt_Weekend omitted is 1, Saturday and Sunday (DATA_CONTRACT.md, Weekend
'   argument), and a joint calendar is filled after it is created.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the counts and sets the default weekend through SetWeekend.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   SetWeekend
'
' NOTES
'   Runs when the instance is created
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CJointCalendar.Class_Initialize"

    Dim Closed()    As Boolean  'The default weekend

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Saturday and Sunday, as Opt_Weekend 1
        mCodeCount = 0
        mUserCount = 0
        mUserRank = 0
        mUserSorted = True
        ReDim Closed(1 To DAYS_PER_WEEK)
        Closed(6) = True
        Closed(7) = True
        SetWeekend Closed

End Sub
