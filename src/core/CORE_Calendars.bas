Attribute VB_Name = "CORE_Calendars"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Calendars
'------------------------------------------------------------------------------
' PURPOSE
'   The built-in holiday calendars: the codes and aliases that name them, the
'   years they cover, Easter, and the closed days of a calendar in a year with
'   their names.
'
' WHY THIS EXISTS
'   Every business-day function judges a date by the same calendars. Keeping
'   their rules, observance, exceptions and names in one module that knows no
'   worksheet means that a holiday is decided one way only, as
'   docs/methodology/CALENDARS.md writes it.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - CalendarList and AliasList, the codes table of the data contract
'     - TryResolveCalendar, a code or an alias to its code
'     - EasterSunday, by the Gregorian algorithm
'     - TryClosedDays, the closed days of a calendar in a year, with names
'     - TryHolidayOf, whether a calendar closes a date, and the name
'   CALC-11 step 1 and CALC-16 steps 1 and 2.
'
' ERROR POLICY
'   No member raises to its caller. The Try members return False with a
'   condition: cdCalendarUnknown for a code that names no calendar, and
'   cdCalendarCoverage for a year outside COVERAGE_FIRST_YEAR to
'   COVERAGE_LAST_YEAR under a calendar other than NONE. The module never
'   builds a worksheet error value.
'
' DEPENDENCIES
'   CORE_Err, for the condition vocabulary; CORE_Parse, for the ASCII text
'   helpers; CORE_Dates, for the weekday locators. No Excel object model.
'   Methodology: docs/methodology/CALENDARS.md, and the calendar codes of
'   docs/methodology/DATA_CONTRACT.md
'
' NOTES
'   - The tables are constants. Each call builds its result afresh, so a
'     caller never holds a structure that another call reads or changes, and
'     the module keeps no state: core code holds no mutable run state
'     (docs/VBA_HOUSE_STYLE.md). A year's list is about twenty dates, built in
'     microseconds; a cache, if a business-day walk needs one, belongs to the
'     caller that owns the walk
'   - Easter is computed as a year, month and day, never from a serial, so it
'     needs no date system
'   - Under the observance rules of CALENDARS.md no holiday moves into another
'     year, so a year's list holds only dates of that year
'   - Option Private Module keeps every member out of the Excel function list.
'     Nothing here is supported API
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'The codes table of the data contract, in its order: rows separated by ";",
    'fields by "|" (code, description, aliases), aliases by ","
    Private Const CALENDAR_TABLE    As String = _
        "EUTA|TARGET settlement days, euro area|TARGET,TARGET2,T2;" & _
        "USNY|New York banking days, on the Federal Reserve holiday schedule|FED;" & _
        "USGS|U.S. Government Securities business days, on SIFMA's recommendations|SIFMA;" & _
        "NYSE|New York Stock Exchange business days|XNYS;" & _
        "GBLO|London banking days, on the bank holidays of England and Wales|LONDON;" & _
        "NONE|No holidays: only the weekend closes a day|"    'Codes, descriptions, aliases

    'The exceptions of CALENDARS.md by calendar: rows separated by ";", fields
    'by "|" (date, C for closed or O for open, name of a closed day)
    Private Const EXCEPTIONS_EUTA   As String = _
        "2001-12-31|C|Euro changeover closing day"                  'EUTA exceptions
    Private Const EXCEPTIONS_USGS   As String = _
        "2001-09-11|C|Market closure;" & _
        "2001-09-12|C|Market closure;" & _
        "2004-06-11|C|National day of mourning;" & _
        "2007-01-02|O|;" & _
        "2007-04-06|O|;" & _
        "2010-04-02|O|;" & _
        "2012-04-06|O|;" & _
        "2012-10-30|C|Hurricane Sandy;" & _
        "2015-04-03|O|;" & _
        "2018-12-05|C|National day of mourning;" & _
        "2021-04-02|O|;" & _
        "2023-04-07|O|;" & _
        "2026-04-03|O|"                                             'USGS exceptions
    Private Const EXCEPTIONS_NYSE   As String = _
        "2001-09-11|C|Market closure;" & _
        "2001-09-12|C|Market closure;" & _
        "2001-09-13|C|Market closure;" & _
        "2001-09-14|C|Market closure;" & _
        "2004-06-11|C|National day of mourning;" & _
        "2007-01-02|C|National day of mourning;" & _
        "2012-10-29|C|Hurricane Sandy;" & _
        "2012-10-30|C|Hurricane Sandy;" & _
        "2018-12-05|C|National day of mourning;" & _
        "2025-01-09|C|National day of mourning"                     'NYSE exceptions
    Private Const EXCEPTIONS_GBLO   As String = _
        "2002-05-27|O|;" & _
        "2002-06-03|C|Golden Jubilee Bank Holiday;" & _
        "2002-06-04|C|Spring Bank Holiday;" & _
        "2011-04-29|C|Royal Wedding Bank Holiday;" & _
        "2012-05-28|O|;" & _
        "2012-06-04|C|Spring Bank Holiday;" & _
        "2012-06-05|C|Diamond Jubilee Bank Holiday;" & _
        "2020-05-04|O|;" & _
        "2020-05-08|C|Early May Bank Holiday (VE Day);" & _
        "2022-05-30|O|;" & _
        "2022-06-02|C|Spring Bank Holiday;" & _
        "2022-06-03|C|Platinum Jubilee Bank Holiday;" & _
        "2022-09-19|C|Bank Holiday for the State Funeral of Queen Elizabeth II;" & _
        "2023-05-08|C|Bank Holiday for the Coronation of King Charles III"  'GBLO exceptions

    'The suffix of a holiday on the day its observance moves it to
    Private Const OBSERVED_SUFFIX   As String = " (observed)"       'Name suffix of a moved holiday

    'The room of a year's list; no calendar closes more than about twenty days
    Private Const MAX_DAYS          As Long = 40                    'Capacity of a year's list

'------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    'The years every built-in calendar covers (CALENDARS.md, Coverage)
    Public Const COVERAGE_FIRST_YEAR    As Long = 2000      'First covered year
    Public Const COVERAGE_LAST_YEAR     As Long = 2199      'Last covered year


'
'------------------------------------------------------------------------------
'
'                                 CODES TABLE
'
'------------------------------------------------------------------------------
'

Public Function CalendarList() As Variant

'
'------------------------------------------------------------------------------
'                         LIST THE BUILT-IN CALENDARS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the built-in calendars: one row per code, with its description.
'
' WHY THIS EXISTS
'   KPR_Dates_Calendars (CALC-16 step 1) returns the codes table, and the
'   table must be the one that TryResolveCalendar reads.
'
' INPUTS
'   None
'
' RETURNS
'   Variant
'     A new two-dimensional array (1 To 6, 1 To 2) of String: the code, then
'     its description, in the order of the data contract's codes table, NONE
'     last.
'
' BEHAVIOR
'   Splits CALENDAR_TABLE into rows and copies each row's first two fields.
'
' ERROR POLICY
'   None. The table is a constant.
'
' DEPENDENCIES
'   CALENDAR_TABLE. CALC-16 step 1
'
' NOTES
'   Each call returns a new array, so a caller may change it freely
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.CalendarList"

    Dim TableRows() As String   'Rows of the table
    Dim Fields()    As String   'Fields of one row
    Dim Result()    As Variant  'Codes and descriptions
    Dim RowIndex    As Long     'Row of the table

'------------------------------------------------------------------------------
' BUILD LIST
'------------------------------------------------------------------------------
    'One row per code, in the order of the table
        TableRows = VBA.Split(CALENDAR_TABLE, ";")
        ReDim Result(1 To UBound(TableRows) + 1, 1 To 2)
        For RowIndex = 0 To UBound(TableRows)
            Fields = VBA.Split(TableRows(RowIndex), "|")
            Result(RowIndex + 1, 1) = Fields(0)
            Result(RowIndex + 1, 2) = Fields(1)
        Next RowIndex

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return the new array
        CalendarList = Result

End Function

Public Function AliasList() As Variant

'
'------------------------------------------------------------------------------
'                          LIST THE CALENDAR ALIASES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the aliases of the built-in calendars: one row per alias, with the
'   code it names.
'
' WHY THIS EXISTS
'   KPR_Dates_CalendarAliases (CALC-16 step 2) returns the aliases of the one
'   table that TryResolveCalendar reads.
'
' INPUTS
'   None
'
' RETURNS
'   Variant
'     A new two-dimensional array (1 To 7, 1 To 2) of String: the alias, then
'     its code, in the order of the codes table and, within a code, of its
'     aliases.
'
' BEHAVIOR
'   Counts the aliases of CALENDAR_TABLE, then copies them with their codes.
'
' ERROR POLICY
'   None. The table is a constant with at least one alias.
'
' DEPENDENCIES
'   CALENDAR_TABLE. CALC-16 step 2
'
' NOTES
'   Each call returns a new array, so a caller may change it freely
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.AliasList"

    Dim TableRows() As String   'Rows of the table
    Dim Fields()    As String   'Fields of one row
    Dim Aliases()   As String   'Aliases of one row
    Dim Result()    As Variant  'Aliases and codes
    Dim RowIndex    As Long     'Row of the table
    Dim AliasIndex  As Long     'Alias of the row
    Dim AliasCount  As Long     'Aliases counted or copied

'------------------------------------------------------------------------------
' COUNT ALIASES
'------------------------------------------------------------------------------
    'Count the aliases of every row
        TableRows = VBA.Split(CALENDAR_TABLE, ";")
        For RowIndex = 0 To UBound(TableRows)
            Fields = VBA.Split(TableRows(RowIndex), "|")
            If VBA.Len(Fields(2)) > 0 Then
                AliasCount = AliasCount + UBound(VBA.Split(Fields(2), ",")) + 1
            End If
        Next RowIndex

'------------------------------------------------------------------------------
' BUILD LIST
'------------------------------------------------------------------------------
    'Copy each alias beside its code
        ReDim Result(1 To AliasCount, 1 To 2)
        AliasCount = 0
        For RowIndex = 0 To UBound(TableRows)
            Fields = VBA.Split(TableRows(RowIndex), "|")
            If VBA.Len(Fields(2)) > 0 Then
                Aliases = VBA.Split(Fields(2), ",")
                For AliasIndex = 0 To UBound(Aliases)
                    AliasCount = AliasCount + 1
                    Result(AliasCount, 1) = Aliases(AliasIndex)
                    Result(AliasCount, 2) = Fields(0)
                Next AliasIndex
            End If
        Next RowIndex

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Return the new array
        AliasList = Result

End Function

Public Function TryResolveCalendar( _
    ByVal TextIn As String, _
    ByRef CodeOut As String, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                          RESOLVE A CODE OR AN ALIAS
'------------------------------------------------------------------------------
' PURPOSE
'   Finds the code of the calendar that a code or an alias names.
'
' WHY THIS EXISTS
'   A calendar may be named by its code or by an alias, in any letter case,
'   and both must resolve through the one table that the listings return
'   (DATA_CONTRACT.md, Calendar codes).
'
' INPUTS
'   TextIn
'     One code or alias. Codes joined with "+" are split by the caller.
'
'   CodeOut (ByRef, output)
'     Assigned only on success: the upper-case code, such as EUTA.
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
'   Removes ASCII spaces and tabs before and after, upper-cases the ASCII
'   letters, then compares the result with each code and each alias of
'   CALENDAR_TABLE.
'
' ERROR POLICY
'   Does not raise. Every failure is False with a condition.
'
' DEPENDENCIES
'   CORE_Parse.AsciiTrim, CORE_Parse.AsciiUpper, CALENDAR_TABLE
'
' NOTES
'   NONE is a code and resolves to itself. A currency code such as EUR is no
'   calendar
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.TryResolveCalendar"

    Dim Key         As String   'Trimmed, upper-case text
    Dim TableRows() As String   'Rows of the table
    Dim Fields()    As String   'Fields of one row
    Dim Aliases()   As String   'Aliases of one row
    Dim RowIndex    As Long     'Row of the table
    Dim AliasIndex  As Long     'Alias of the row

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Default outcome is an unknown calendar
        TryResolveCalendar = False
        Condition = cdCalendarUnknown
    'Compare without blanks around and without letter case
        Key = CORE_Parse.AsciiUpper(CORE_Parse.AsciiTrim(TextIn))
        If VBA.Len(Key) = 0 Then Exit Function

'------------------------------------------------------------------------------
' SEARCH TABLE
'------------------------------------------------------------------------------
    'The first code or alias that matches decides
        TableRows = VBA.Split(CALENDAR_TABLE, ";")
        For RowIndex = 0 To UBound(TableRows)
            Fields = VBA.Split(TableRows(RowIndex), "|")
            If VBA.StrComp(Key, Fields(0), vbBinaryCompare) = 0 Then
                CodeOut = Fields(0)
                Condition = cdNone
                TryResolveCalendar = True
                Exit Function
            End If
            If VBA.Len(Fields(2)) > 0 Then
                Aliases = VBA.Split(Fields(2), ",")
                For AliasIndex = 0 To UBound(Aliases)
                    If VBA.StrComp(Key, Aliases(AliasIndex), vbBinaryCompare) = 0 Then
                        CodeOut = Fields(0)
                        Condition = cdNone
                        TryResolveCalendar = True
                        Exit Function
                    End If
                Next AliasIndex
            End If
        Next RowIndex

End Function

'
'------------------------------------------------------------------------------
'
'                                 CLOSED DAYS
'
'------------------------------------------------------------------------------
'

Public Function EasterSunday(ByVal YearIn As Long) As Date

'
'------------------------------------------------------------------------------
'                         FIND EASTER SUNDAY OF A YEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Easter Sunday of a year of the Gregorian calendar.
'
' WHY THIS EXISTS
'   Good Friday and Easter Monday close EUTA, USGS, NYSE and GBLO, and are
'   two days before and one day after Easter Sunday (CALENDARS.md, Easter).
'
' INPUTS
'   YearIn
'     A calendar year from 1900 to 9999, the years of the supported window.
'
' RETURNS
'   Date
'     Easter Sunday of YearIn, a date from 22 March to 25 April.
'
' BEHAVIOR
'   Applies the anonymous Gregorian algorithm (Meeus, Jones and Butcher):
'   the golden number, the century corrections, the epact and the weekday
'   give the month and the day, from which DateSerial builds the date.
'
' ERROR POLICY
'   None. Total for the years of the window.
'
' DEPENDENCIES
'   VBA.DateSerial. CALENDARS.md, Easter; SRC-54
'
' NOTES
'   Integer division and Mod on positive values only, so the result is the
'   same on every host
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.EasterSunday"

    Dim Golden          As Long 'Year in the 19-year lunar cycle
    Dim Century         As Long 'Century number
    Dim YearOfCentury   As Long 'Year within the century
    Dim Epact           As Long 'Days from the new moon, corrected
    Dim SundayOffset    As Long 'Days to the next Sunday, corrected
    Dim Correction      As Long 'Correction for the 29- and 30-day epacts
    Dim MonthOut        As Long 'Month of Easter
    Dim DayOut          As Long 'Day of Easter

'------------------------------------------------------------------------------
' COMPUTE DATE
'------------------------------------------------------------------------------
    'The paschal full moon after the century corrections
        Golden = YearIn Mod 19
        Century = YearIn \ 100
        YearOfCentury = YearIn Mod 100
        Epact = (19 * Golden + Century - Century \ 4 - _
            (Century - (Century + 8) \ 25 + 1) \ 3 + 15) Mod 30
    'The Sunday that follows it
        SundayOffset = (32 + 2 * (Century Mod 4) + 2 * (YearOfCentury \ 4) - Epact - _
            (YearOfCentury Mod 4)) Mod 7
        Correction = (Golden + 11 * Epact + 22 * SundayOffset) \ 451
    'Month and day from the days after 21 March
        MonthOut = (Epact + SundayOffset - 7 * Correction + 114) \ 31
        DayOut = ((Epact + SundayOffset - 7 * Correction + 114) Mod 31) + 1

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Build the date from its parts
        EasterSunday = VBA.DateSerial(YearIn, MonthOut, DayOut)

End Function

Public Function TryClosedDays( _
    ByVal Code As String, _
    ByVal YearIn As Long, _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                        LIST THE CLOSED DAYS OF A YEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Lists the days that a built-in calendar closes in a year, with their
'   names, in date order.
'
' WHY THIS EXISTS
'   CALC-11 step 1: a date is a holiday when a rule or an exception closes it
'   in its year, on the holiday's own date and on the date its observance
'   moves it to. Building the whole year at once applies the observance and
'   the exceptions in one place.
'
' INPUTS
'   Code
'     A code of the codes table, in upper case, as TryResolveCalendar returns
'     it.
'
'   YearIn
'     The calendar year.
'
'   Dates (ByRef, output)
'     Assigned on success: a new array (1 To Count) of the closed days, in
'     ascending order, each once; erased when Count is 0.
'
'   DayNames (ByRef, output)
'     Assigned on success: a new array (1 To Count), the name of each day.
'
'   Count (ByRef, output)
'     Assigned on success: the number of closed days, 0 for NONE.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     True when the outputs were assigned. False with cdCalendarUnknown for a
'     code that is not in the table, then cdCalendarCoverage for a year
'     outside COVERAGE_FIRST_YEAR to COVERAGE_LAST_YEAR, except under NONE,
'     which closes no day in any year.
'
' BEHAVIOR
'   Adds the calendar's holidays of the year on their own dates, adds the
'   days that observance moves them to, applies the exceptions of the year
'   (an open row removes a day, a closed row adds one), then sorts the days.
'   A weekend holiday is listed: membership does not depend on the weekend
'   (CALC-11 step 4).
'
' ERROR POLICY
'   Does not raise. Every failure is False with a condition, and leaves the
'   outputs unchanged.
'
' DEPENDENCIES
'   AddEutaRules, AddUsRules, AddGbloRules, ApplyExceptions, SortDays.
'   CALC-11 steps 1, 4 and 5; CALENDARS.md
'
' NOTES
'   A moved holiday is named with " (observed)" after its name, and an
'   exception as its table writes it (CALENDARS.md, Names)
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.TryClosedDays"

    Dim Resolved    As String   'The code that Code names
    Dim WorkDates() As Date     'Closed days, unsorted
    Dim WorkNames() As String   'Their names
    Dim WorkCount   As Long     'Days held
    Dim DayIndex    As Long     'Day being copied

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Default outcome is failure with an explicit condition
        TryClosedDays = False
        Condition = cdNone
        ReDim WorkDates(1 To MAX_DAYS)
        ReDim WorkNames(1 To MAX_DAYS)

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'The code first, as the table writes it, then the year
        If Not TryResolveCalendar(Code, Resolved, Condition) Then Exit Function
        If VBA.StrComp(Resolved, Code, vbBinaryCompare) <> 0 Then
            Condition = cdCalendarUnknown
            Exit Function
        End If
        If (Code <> "NONE") And _
            ((YearIn < COVERAGE_FIRST_YEAR) Or (YearIn > COVERAGE_LAST_YEAR)) Then
            Condition = cdCalendarCoverage
            Exit Function
        End If

'------------------------------------------------------------------------------
' BUILD YEAR
'------------------------------------------------------------------------------
    'The rules with their observance, then the exceptions
        Select Case Code
            Case "EUTA"
                AddEutaRules YearIn, WorkDates, WorkNames, WorkCount
            Case "USNY", "USGS", "NYSE"
                AddUsRules Code, YearIn, WorkDates, WorkNames, WorkCount
            Case "GBLO"
                AddGbloRules YearIn, WorkDates, WorkNames, WorkCount
            Case Else
                WorkCount = 0
        End Select
        ApplyExceptions Code, YearIn, WorkDates, WorkNames, WorkCount
    'Ascending dates
        SortDays WorkDates, WorkNames, WorkCount

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Copy the days into new arrays of their exact length
        If WorkCount = 0 Then
            Erase Dates
            Erase DayNames
        Else
            ReDim Dates(1 To WorkCount)
            ReDim DayNames(1 To WorkCount)
            For DayIndex = 1 To WorkCount
                Dates(DayIndex) = WorkDates(DayIndex)
                DayNames(DayIndex) = WorkNames(DayIndex)
            Next DayIndex
        End If
        Count = WorkCount
        TryClosedDays = True

End Function

Public Function TryHolidayOf( _
    ByVal Code As String, _
    ByVal DateIn As Date, _
    ByRef IsHoliday As Boolean, _
    ByRef NameOut As String, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                    TEST WHETHER A CALENDAR CLOSES A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a built-in calendar closes a date, and the holiday's
'   name.
'
' WHY THIS EXISTS
'   KPR_Dates_IsHoliday and KPR_Dates_HolidayName (CALC-11, CALC-16 step 3)
'   ask this of one date; the answer must be the list of TryClosedDays.
'
' INPUTS
'   Code
'     A code of the codes table, in upper case.
'
'   DateIn
'     A date-only VBA Date.
'
'   IsHoliday (ByRef, output)
'     Assigned on success: True when the calendar closes DateIn.
'
'   NameOut (ByRef, output)
'     Assigned on success: the holiday's name, or vbNullString.
'
'   Condition (ByRef, output)
'     Always assigned: cdNone, or the condition of TryClosedDays.
'
' RETURNS
'   Boolean
'     True when the outputs were assigned. False with cdCalendarUnknown or
'     cdCalendarCoverage, for the year of DateIn.
'
' BEHAVIOR
'   Lists the closed days of the year of DateIn, then looks for DateIn.
'
' ERROR POLICY
'   Does not raise. Every failure is False with a condition, and leaves the
'   outputs unchanged.
'
' DEPENDENCIES
'   TryClosedDays. CALC-11 step 1, CALC-16 step 3
'
' NOTES
'   A date with a time of day is never a holiday: the caller removes the time
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.TryHolidayOf"

    Dim Dates()     As Date     'Closed days of the year
    Dim DayNames()  As String   'Their names
    Dim Count       As Long     'Days in the year
    Dim DayIndex    As Long     'Day being compared

'------------------------------------------------------------------------------
' LIST YEAR
'------------------------------------------------------------------------------
    'The condition of the year decides failure
        If Not TryClosedDays(Code, VBA.Year(DateIn), Dates, DayNames, Count, Condition) Then
            TryHolidayOf = False
            Exit Function
        End If

'------------------------------------------------------------------------------
' SEARCH YEAR
'------------------------------------------------------------------------------
    'Open unless the list holds the date
        IsHoliday = False
        NameOut = vbNullString
        For DayIndex = 1 To Count
            If Dates(DayIndex) = DateIn Then
                IsHoliday = True
                NameOut = DayNames(DayIndex)
                Exit For
            End If
        Next DayIndex
        TryHolidayOf = True

End Function

'
'------------------------------------------------------------------------------
'
'                                CALENDAR RULES
'
'------------------------------------------------------------------------------
'

Private Sub AddEutaRules( _
    ByVal YearIn As Long, _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long)
'
'------------------------------------------------------------------------------
'                          ADD THE HOLIDAYS OF TARGET
'------------------------------------------------------------------------------
' PURPOSE
'   Adds the six TARGET closing days of a year, which are never moved.
'
' WHY THIS EXISTS
'   TARGET has no substitute days: its closing days are fixed dates and the
'   two days around Easter (CALENDARS.md, EUTA).
'
' INPUTS
'   YearIn
'     The calendar year.
'
'   Dates
'     The days of the year's list, extended in place.
'
'   DayNames
'     Their names, extended in place.
'
'   Count
'     The days held, increased in place.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds New Year's Day, Good Friday, Easter Monday, Labour Day, Christmas
'   Day and Boxing Day.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   EasterSunday, AddDay. CALENDARS.md, EUTA; SRC-14, SRC-16, SRC-17
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

    'Fixed dates and the two days around Easter
        AddDay Dates, DayNames, Count, VBA.DateSerial(YearIn, 1, 1), "New Year's Day"
        AddDay Dates, DayNames, Count, EasterSunday(YearIn) - 2, "Good Friday"
        AddDay Dates, DayNames, Count, EasterSunday(YearIn) + 1, "Easter Monday"
        AddDay Dates, DayNames, Count, VBA.DateSerial(YearIn, 5, 1), "Labour Day"
        AddDay Dates, DayNames, Count, VBA.DateSerial(YearIn, 12, 25), "Christmas Day"
        AddDay Dates, DayNames, Count, VBA.DateSerial(YearIn, 12, 26), "Boxing Day"

End Sub

Private Sub AddUsRules( _
    ByVal Code As String, _
    ByVal YearIn As Long, _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long)
'
'------------------------------------------------------------------------------
'                 ADD THE HOLIDAYS OF A UNITED STATES CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Adds the holidays of USNY, USGS or NYSE in a year, with their observance.
'
' WHY THIS EXISTS
'   The three calendars share the federal holidays and differ only in Good
'   Friday, Columbus Day, Veterans Day and the Saturday rule, so one engine
'   with those differences as parameters keeps them aligned.
'
' INPUTS
'   Code
'     USNY, USGS or NYSE.
'
'   YearIn
'     The calendar year.
'
'   Dates, DayNames, Count (ByRef)
'     The year's list, extended in place.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds, in calendar order: New Year's Day, Martin Luther King Jr. Day,
'   Washington's Birthday, Good Friday (USGS and NYSE), Memorial Day,
'   Juneteenth (from 2022), Independence Day, Labor Day, Columbus Day and
'   Veterans Day (USNY and USGS), Thanksgiving Day and Christmas Day. Each
'   fixed date goes through AddUsFixed for its observance.
'
' ERROR POLICY
'   None. The weekday locators cannot fail for a covered year.
'
' DEPENDENCIES
'   AddUsFixed, AddDay, EasterSunday, CORE_Dates.TryNthWeekday,
'   CORE_Dates.TryLastWeekday. CALENDARS.md, USNY, USGS and NYSE
'
' NOTES
'   The Saturday rule: USNY moves no Saturday holiday; USGS and NYSE move a
'   Saturday holiday to the Friday before, except New Year's Day, and USGS
'   except Veterans Day too (CALENDARS.md, Observance)
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.AddUsRules"

    Dim Found           As Date         'A located weekday
    Dim Condition       As KPRCondition 'Condition of a locator; always cdNone here
    Dim MovesSaturday   As Boolean      'True when a Saturday holiday moves to Friday

'------------------------------------------------------------------------------
' ADD HOLIDAYS
'------------------------------------------------------------------------------
    'USNY keeps a Saturday holiday where it falls
        MovesSaturday = (Code <> "USNY")
    'January and February
        AddUsFixed Dates, DayNames, Count, VBA.DateSerial(YearIn, 1, 1), "New Year's Day", False
        If CORE_Dates.TryNthWeekday(YearIn, 1, 1, 3, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Martin Luther King Jr. Day"
        End If
        If CORE_Dates.TryNthWeekday(YearIn, 2, 1, 3, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Washington's Birthday"
        End If
    'Good Friday, on the two market calendars
        If Code <> "USNY" Then
            AddDay Dates, DayNames, Count, EasterSunday(YearIn) - 2, "Good Friday"
        End If
    'May to July
        If CORE_Dates.TryLastWeekday(YearIn, 5, 1, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Memorial Day"
        End If
        If YearIn >= 2022 Then
            AddUsFixed Dates, DayNames, Count, VBA.DateSerial(YearIn, 6, 19), "Juneteenth", _
                MovesSaturday
        End If
        AddUsFixed Dates, DayNames, Count, VBA.DateSerial(YearIn, 7, 4), "Independence Day", _
            MovesSaturday
    'September to November
        If CORE_Dates.TryNthWeekday(YearIn, 9, 1, 1, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Labor Day"
        End If
        If Code <> "NYSE" Then
            If CORE_Dates.TryNthWeekday(YearIn, 10, 1, 2, True, Found, Condition) Then
                AddDay Dates, DayNames, Count, Found, "Columbus Day"
            End If
            AddUsFixed Dates, DayNames, Count, VBA.DateSerial(YearIn, 11, 11), "Veterans Day", False
        End If
        If CORE_Dates.TryNthWeekday(YearIn, 11, 4, 4, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Thanksgiving Day"
        End If
    'December
        AddUsFixed Dates, DayNames, Count, VBA.DateSerial(YearIn, 12, 25), "Christmas Day", _
            MovesSaturday

End Sub

Private Sub AddUsFixed( _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long, _
    ByVal Holiday As Date, _
    ByVal HolidayName As String, _
    ByVal MovesSaturday As Boolean)
'
'------------------------------------------------------------------------------
'                      ADD A FIXED UNITED STATES HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a fixed-date holiday and, when it falls on a weekend, the day its
'   observance moves it to.
'
' WHY THIS EXISTS
'   The three United States calendars move a Sunday holiday to the Monday
'   after and differ only on a Saturday (CALENDARS.md, Observance).
'
' INPUTS
'   Dates
'     The days of the year's list, extended in place.
'
'   DayNames
'     Their names, extended in place.
'
'   Count
'     The days held, increased in place.
'
'   Holiday
'     The holiday's own date.
'
'   HolidayName
'     Its name.
'
'   MovesSaturday
'     True when a Saturday holiday moves to the Friday before.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds the holiday's own date, then a Sunday holiday on the Monday after,
'   or a Saturday holiday on the Friday before when MovesSaturday is True,
'   named with " (observed)".
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   AddDay, VBA.Weekday. CALENDARS.md, Observance
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

    'The holiday's own date is always closed
        AddDay Dates, DayNames, Count, Holiday, HolidayName
    'Then the day its observance moves it to
        Select Case VBA.Weekday(Holiday, vbMonday)
            Case 7
                AddDay Dates, DayNames, Count, Holiday + 1, HolidayName & OBSERVED_SUFFIX
            Case 6
                If MovesSaturday Then
                    AddDay Dates, DayNames, Count, Holiday - 1, HolidayName & OBSERVED_SUFFIX
                End If
            Case Else
        End Select

End Sub

Private Sub AddGbloRules( _
    ByVal YearIn As Long, _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long)
'
'------------------------------------------------------------------------------
'                  ADD THE BANK HOLIDAYS OF ENGLAND AND WALES
'------------------------------------------------------------------------------
' PURPOSE
'   Adds the bank holidays of a year in London, with their substitute days.
'
' WHY THIS EXISTS
'   A bank holiday on a weekend moves to the next weekday that is not already
'   a bank holiday, so the substitutes depend on the other holidays of the
'   year and are added once every rule date is known.
'
' INPUTS
'   YearIn
'     The calendar year.
'
'   Dates, DayNames, Count (ByRef)
'     The year's list, extended in place.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds New Year's Day, Good Friday, Easter Monday, the Early May, Spring and
'   Summer Bank Holidays, Christmas Day and Boxing Day on their rule dates,
'   then moves New Year's Day, Christmas Day and Boxing Day, in that order,
'   when they fall on a weekend.
'
' ERROR POLICY
'   None. The weekday locators cannot fail for a covered year.
'
' DEPENDENCIES
'   AddGbloSubstitute, AddDay, EasterSunday, CORE_Dates.TryNthWeekday,
'   CORE_Dates.TryLastWeekday. CALENDARS.md, GBLO; SRC-41, SRC-43, SRC-44
'
' NOTES
'   Christmas Day moves before Boxing Day: on a Saturday 25 December the
'   substitutes are Monday 27 and Tuesday 28; on a Sunday 25 December Boxing
'   Day is Monday 26 and Christmas Day moves to Tuesday 27
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.AddGbloRules"

    Dim Found       As Date         'A located weekday
    Dim Condition   As KPRCondition 'Condition of a locator; always cdNone here

'------------------------------------------------------------------------------
' ADD RULE DATES
'------------------------------------------------------------------------------
    'New Year's Day and Easter
        AddDay Dates, DayNames, Count, VBA.DateSerial(YearIn, 1, 1), "New Year's Day"
        AddDay Dates, DayNames, Count, EasterSunday(YearIn) - 2, "Good Friday"
        AddDay Dates, DayNames, Count, EasterSunday(YearIn) + 1, "Easter Monday"
    'The three Monday bank holidays
        If CORE_Dates.TryNthWeekday(YearIn, 5, 1, 1, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Early May Bank Holiday"
        End If
        If CORE_Dates.TryLastWeekday(YearIn, 5, 1, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Spring Bank Holiday"
        End If
        If CORE_Dates.TryLastWeekday(YearIn, 8, 1, True, Found, Condition) Then
            AddDay Dates, DayNames, Count, Found, "Summer Bank Holiday"
        End If
    'Christmas
        AddDay Dates, DayNames, Count, VBA.DateSerial(YearIn, 12, 25), "Christmas Day"
        AddDay Dates, DayNames, Count, VBA.DateSerial(YearIn, 12, 26), "Boxing Day"

'------------------------------------------------------------------------------
' ADD SUBSTITUTES
'------------------------------------------------------------------------------
    'In order, so that Christmas Day takes its substitute before Boxing Day
        AddGbloSubstitute Dates, DayNames, Count, VBA.DateSerial(YearIn, 1, 1), "New Year's Day"
        AddGbloSubstitute Dates, DayNames, Count, VBA.DateSerial(YearIn, 12, 25), "Christmas Day"
        AddGbloSubstitute Dates, DayNames, Count, VBA.DateSerial(YearIn, 12, 26), "Boxing Day"

End Sub

Private Sub AddGbloSubstitute( _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long, _
    ByVal Holiday As Date, _
    ByVal HolidayName As String)
'
'------------------------------------------------------------------------------
'                         ADD A LONDON SUBSTITUTE DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Adds the substitute day of a bank holiday that falls on a weekend.
'
' WHY THIS EXISTS
'   A bank holiday on a weekend moves to the next weekday that is not already
'   a bank holiday (CALENDARS.md, Observance; SRC-41, SRC-44).
'
' INPUTS
'   Dates
'     The days of the year's list, extended in place.
'
'   DayNames
'     Their names, extended in place.
'
'   Count
'     The days held, increased in place.
'
'   Holiday
'     The holiday's own date, already in the list.
'
'   HolidayName
'     Its name.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Leaves a weekday holiday alone. Otherwise walks forward from the next day
'   past weekend days and days the list already holds, and adds the first
'   other day, named with " (observed)".
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   AddDay, HoldsDay, VBA.Weekday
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
    Const PROC_NAME     As String = "CORE_Calendars.AddGbloSubstitute"

    Dim Target  As Date 'Candidate substitute day

'------------------------------------------------------------------------------
' ADD SUBSTITUTE
'------------------------------------------------------------------------------
    'A weekday holiday keeps its date
        If VBA.Weekday(Holiday, vbMonday) < 6 Then Exit Sub
    'The next weekday that the list does not already close
        Target = Holiday + 1
        Do While (VBA.Weekday(Target, vbMonday) >= 6) Or HoldsDay(Dates, Count, Target)
            Target = Target + 1
        Loop
        AddDay Dates, DayNames, Count, Target, HolidayName & OBSERVED_SUFFIX

End Sub

'
'------------------------------------------------------------------------------
'
'                            EXCEPTIONS AND THE LIST
'
'------------------------------------------------------------------------------
'

Private Sub ApplyExceptions( _
    ByVal Code As String, _
    ByVal YearIn As Long, _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long)
'
'------------------------------------------------------------------------------
'                      APPLY THE EXCEPTIONS OF A CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Applies the exceptions of a calendar that fall in a year: an open row
'   removes its day, a closed row adds it with its name.
'
' WHY THIS EXISTS
'   One-off closures and moved holidays are recorded as rows, with their
'   sources, in CALENDARS.md; each calendar keeps its rows in one constant.
'
' INPUTS
'   Code
'     A code of the codes table.
'
'   YearIn
'     The calendar year.
'
'   Dates, DayNames, Count (ByRef)
'     The year's list, changed in place.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Selects the calendar's table, then for each row of the year reads the
'   date from its digits and removes or adds the day.
'
' ERROR POLICY
'   None. The tables are constants of fixed form.
'
' DEPENDENCIES
'   AddDay, RemoveDay, EXCEPTIONS_EUTA, EXCEPTIONS_USGS, EXCEPTIONS_NYSE,
'   EXCEPTIONS_GBLO. CALENDARS.md, the exception tables
'
' NOTES
'   USNY and NONE have no exception. The date is read from fixed positions of
'   ASCII digits, not converted from text, so no regional setting applies
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.ApplyExceptions"

    Dim Table       As String   'Exception rows of the calendar
    Dim TableRows() As String   'One row each
    Dim Fields()    As String   'Date, kind, name
    Dim RowIndex    As Long     'Row being applied
    Dim RowDate     As Date     'Date of the row

'------------------------------------------------------------------------------
' SELECT TABLE
'------------------------------------------------------------------------------
    'The rows of the calendar, if any
        Select Case Code
            Case "EUTA"
                Table = EXCEPTIONS_EUTA
            Case "USGS"
                Table = EXCEPTIONS_USGS
            Case "NYSE"
                Table = EXCEPTIONS_NYSE
            Case "GBLO"
                Table = EXCEPTIONS_GBLO
            Case Else
                Table = vbNullString
        End Select
        If VBA.Len(Table) = 0 Then Exit Sub

'------------------------------------------------------------------------------
' APPLY ROWS
'------------------------------------------------------------------------------
    'Only the rows of the year change its list
        TableRows = VBA.Split(Table, ";")
        For RowIndex = 0 To UBound(TableRows)
            Fields = VBA.Split(TableRows(RowIndex), "|")
            If VBA.CLng(VBA.Left$(Fields(0), 4)) = YearIn Then
                RowDate = VBA.DateSerial(YearIn, VBA.CLng(VBA.Mid$(Fields(0), 6, 2)), _
                    VBA.CLng(VBA.Mid$(Fields(0), 9, 2)))
                If Fields(1) = "O" Then
                    RemoveDay Dates, DayNames, Count, RowDate
                Else
                    AddDay Dates, DayNames, Count, RowDate, Fields(2)
                End If
            End If
        Next RowIndex

End Sub

Private Sub AddDay( _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long, _
    ByVal DayIn As Date, _
    ByVal DayName As String)
'
'------------------------------------------------------------------------------
'                            ADD A DAY TO THE LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Appends a closed day with its name, unless the list already holds it.
'
' WHY THIS EXISTS
'   Every rule and exception adds days through one procedure, so the list
'   stays a set.
'
' INPUTS
'   Dates
'     The days of the year's list, extended in place.
'
'   DayNames
'     Their names, extended in place.
'
'   Count
'     The days held, increased in place.
'
'   DayIn
'     The closed day.
'
'   DayName
'     Its name.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Returns when the list holds DayIn; otherwise stores it after the last day.
'
' ERROR POLICY
'   None. MAX_DAYS leaves room for every calendar's year.
'
' DEPENDENCIES
'   HoldsDay
'
' NOTES
'   A day already listed keeps its first name. The rules of CALENDARS.md never
'   close one day twice in one calendar
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

    'Each day once
        If HoldsDay(Dates, Count, DayIn) Then Exit Sub
        Count = Count + 1
        Dates(Count) = DayIn
        DayNames(Count) = DayName

End Sub

Private Sub RemoveDay( _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByRef Count As Long, _
    ByVal DayIn As Date)
'
'------------------------------------------------------------------------------
'                          REMOVE A DAY FROM THE LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Removes a day from the list, if the list holds it.
'
' WHY THIS EXISTS
'   An open exception reopens a day that a rule closes.
'
' INPUTS
'   Dates
'     The days of the year's list, changed in place.
'
'   DayNames
'     Their names, changed in place.
'
'   Count
'     The days held, decreased in place.
'
'   DayIn
'     The day to reopen.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Finds the day and moves every later day down by one.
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
    Const PROC_NAME     As String = "CORE_Calendars.RemoveDay"

    Dim DayIndex    As Long 'Day being compared
    Dim MoveIndex   As Long 'Day being moved down

'------------------------------------------------------------------------------
' REMOVE DAY
'------------------------------------------------------------------------------
    'Close the gap that the day leaves
        For DayIndex = 1 To Count
            If Dates(DayIndex) = DayIn Then
                For MoveIndex = DayIndex To Count - 1
                    Dates(MoveIndex) = Dates(MoveIndex + 1)
                    DayNames(MoveIndex) = DayNames(MoveIndex + 1)
                Next MoveIndex
                Count = Count - 1
                Exit Sub
            End If
        Next DayIndex

End Sub

Private Function HoldsDay( _
    ByRef Dates() As Date, _
    ByVal Count As Long, _
    ByVal DayIn As Date) As Boolean
'
'------------------------------------------------------------------------------
'                      TEST WHETHER THE LIST HOLDS A DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether the first Count days of the list hold a day.
'
' WHY THIS EXISTS
'   Adding a day and choosing a London substitute both ask it.
'
' INPUTS
'   Dates
'     The days of the year's list.
'
'   Count
'     The days held.
'
'   DayIn
'     The day to look for.
'
' RETURNS
'   Boolean
'     True when the list holds DayIn.
'
' BEHAVIOR
'   Compares each held day with DayIn.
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
    Const PROC_NAME     As String = "CORE_Calendars.HoldsDay"

    Dim DayIndex    As Long 'Day being compared

'------------------------------------------------------------------------------
' SEARCH LIST
'------------------------------------------------------------------------------
    'Linear search of a short list
        HoldsDay = False
        For DayIndex = 1 To Count
            If Dates(DayIndex) = DayIn Then
                HoldsDay = True
                Exit Function
            End If
        Next DayIndex

End Function

Private Sub SortDays( _
    ByRef Dates() As Date, _
    ByRef DayNames() As String, _
    ByVal Count As Long)
'
'------------------------------------------------------------------------------
'                            SORT THE LIST BY DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts the first Count days of the list in ascending order, keeping each
'   name beside its day.
'
' WHY THIS EXISTS
'   Rules, substitutes and exceptions add days out of order.
'
' INPUTS
'   Dates
'     The days of the year's list, sorted in place.
'
'   DayNames
'     Their names, moved with them.
'
'   Count
'     The days held.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Inserts each day after the held days that are not later than it.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   None
'
' NOTES
'   An insertion sort: the list is short and nearly in order
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Calendars.SortDays"

    Dim DayIndex    As Long     'Day being inserted
    Dim Position    As Long     'Where it goes
    Dim HeldDate    As Date     'The day being inserted
    Dim HeldName    As String   'Its name

'------------------------------------------------------------------------------
' SORT LIST
'------------------------------------------------------------------------------
    'Insert each day after the earlier days before it
        For DayIndex = 2 To Count
            HeldDate = Dates(DayIndex)
            HeldName = DayNames(DayIndex)
            Position = DayIndex - 1
            Do While Position >= 1
                If Dates(Position) <= HeldDate Then Exit Do
                Dates(Position + 1) = Dates(Position)
                DayNames(Position + 1) = DayNames(Position)
                Position = Position - 1
            Loop
            Dates(Position + 1) = HeldDate
            DayNames(Position + 1) = HeldName
        Next DayIndex

End Sub
