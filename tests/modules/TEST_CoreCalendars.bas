Attribute VB_Name = "TEST_CoreCalendars"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: TEST_CoreCalendars
'------------------------------------------------------------------------------
' PURPOSE
'   Tests of CORE_Calendars: the codes table and its aliases, Easter in every
'   covered year, each calendar against its publisher's own list, the full
'   lists of the boundary years with their names, the coverage, and the
'   independence of the results a caller receives
'
' WHY THIS EXISTS
'   A calendar that misses one holiday still returns plausible dates. These
'   cases compare the closed days with the lists the publishers print, for the
'   years they print, and with every rule and exception of
'   docs/methodology/CALENDARS.md around the years where they act
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   RunCoreCalendarsTests runs the suite. Option Private Module keeps it out of
'   the workbook's external surface. The cases change no Excel state.
'   CertifyCoreCalendars certifies its normal run, as
'   .github/excel-evidence-policy.json lists it
'
' ERROR POLICY
'   As TEST_Harness.EndRun: a run that does not pass raises
'   TEST_Harness.ERR_TEST_FAILED, or the unexpected error that escaped the
'   runner. A refused start raises TEST_Harness.ERR_TEST_DIRTY_START
'
' DEPENDENCIES
'   CORE_Calendars, CORE_Err, TEST_Harness
'
' NOTES
'   - Sources of the expected values:
'     - published-lists: the weekdays each publisher closes, read on
'       2026-12-17: gov.uk for GBLO, 2021 to 2029 (SRC-42); the Federal
'       Reserve's K.8 table for USNY, 2026 to 2030 (SRC-19); the NYSE's table
'       for NYSE, 2026 to 2028 (SRC-33); SIFMA's archive and schedule for
'       USGS, 2015 to 2026 (SRC-25, SRC-24), with Presidents Day of 2015 and
'       2016 and the closure of 2018-12-05 from SRC-26 and SRC-31
'     - easter: the U.S. Census Bureau's table for 2000 to 2099 (SRC-55); for
'       2100 to 2199 no published table was reached, and the dates are those
'       of tests/derivations/calendar_reference.py, a second formulation of
'       the algorithm
'     - year-lists: tests/derivations/calendar_reference.py, written from
'       CALENDARS.md; illustrative, a cross-check of the names and the weekend
'       dates that no publisher lists
'   - tests/test_calendar_reference.py keeps every literal of this module
'     equal to the published lists and to the reference
'   - In a development workbook, type TEST_CoreCalendars.RunCoreCalendarsTests
'     in the Immediate window
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'A complete run starts every case and evaluates every assertion once
    Private Const SUITE_NAME            As String = "core-calendars"    'Suite name in the run log
    Private Const EXPECTED_CASES        As Long = 9                     'Cases a complete run starts
    Private Const EXPECTED_ASSERTIONS   As Long = 337                   'Assertions a complete run evaluates

    'The text of an open day in a probe
    Private Const OPEN_DAY              As String = "open"              'No holiday on the date


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub RunCoreCalendarsTests()

'
'------------------------------------------------------------------------------
'                           RUN CORE CALENDAR TESTS
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case in a fixed order between BeginRun and EndRun. A passing run
'   ends with RESULT=PASS; suite=core-calendars; operation=PASS;
'   completeness=COMPLETE; cases=9; assertions=337; failures=0; cleanup=PASS;
'   recovery=NONE
'
' WHY THIS EXISTS
'   One entry point runs the suite and reports it through the harness, so that
'   a run is complete or visibly incomplete
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Starts the run, calls each case, then passes any error that escaped them to
'   EndRun
'
' ERROR POLICY
'   An error escaping a case handler is passed to EndRun, which reports it and
'   re-raises it unchanged. BeginRun's refusal propagates directly
'
' DEPENDENCIES
'   TEST_Harness.BeginRun, TEST_Harness.EndRun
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.RunCoreCalendarsTests"

    Dim ErrNumber       As Long     'Runner error number; 0 for none
    Dim ErrSource       As String   'Runner error source
    Dim ErrDescription  As String   'Runner error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start the run; a refused start propagates directly
        TEST_Harness.BeginRun SUITE_NAME, "NORMAL", EXPECTED_CASES, EXPECTED_ASSERTIONS
    'Send an error that escapes a case to the runner handler
        On Error GoTo RunFailed

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run every case in a fixed order
        CaseCodesTable
        CaseResolve
        CaseEaster
        CasePublishedLists
        CaseYearLists
        CaseCoverage
        CaseHolidayOf
        CaseInvariants
        CaseRepeatable

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore normal error handling
        On Error GoTo 0
    'Report the run, raising its failure or the escaped error
        TEST_Harness.EndRun ErrNumber, ErrSource, ErrDescription
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
RunFailed:
    'Capture the escaped error
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
    'Finish the run with the captured error
        Resume Finish

End Sub

Public Sub CertifyCoreCalendars( _
    ByVal Folder As String, _
    ByVal Fixtures As String)
'
'------------------------------------------------------------------------------
'                              CERTIFY THE SUITE
'------------------------------------------------------------------------------
' PURPOSE
'   Certifies the suite's normal run and saves its evidence in the folder.
'
' WHY THIS EXISTS
'   The certification entry point that .github/excel-evidence-policy.json names.
'
' INPUTS
'   Folder
'     The evidence folder.
'
'   Fixtures
'     The tests/fixtures/ folder, which this suite does not read.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs RunCoreCalendarsTests, saves its log, certifies the run, then saves
'   the certification log.
'
' ERROR POLICY
'   TEST_Harness.EndCertification raises when the certification did not pass.
'
' DEPENDENCIES
'   RunCoreCalendarsTests, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.CertifyCoreCalendars"

    Dim RunErrorNumber          As Long     'Error that ended the run; 0 for none
    Dim RunErrorDescription     As String   'Its description

'------------------------------------------------------------------------------
' CERTIFY
'------------------------------------------------------------------------------
    'Refuse state left by an earlier run and start the certification
        TEST_Harness.BeginCertification SUITE_NAME
    'Run the suite and capture the error that ended it
        On Error Resume Next
        RunCoreCalendarsTests
        RunErrorNumber = Err.Number
        RunErrorDescription = Err.Description
    'Restore normal error handling
        On Error GoTo 0
    'Save the log and certify the run
        TEST_Harness.SaveLog Folder & "\core-calendars.log"
        TEST_Harness.CertifyRun "NORMAL", True, RunErrorNumber, RunErrorDescription
    'Save the certification log, raising when the certification did not pass
        TEST_Harness.EndCertification Folder & "\core-calendars-certification.log"

End Sub

'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseCodesTable()

'
'------------------------------------------------------------------------------
'                            CHECK THE CODES TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   The calendars and the aliases are the codes table of the data contract, and
'   each call returns a new array. 3 assertions.
'
' WHY THIS EXISTS
'   CALC-16 steps 1 and 2 return this table, and every calendar argument
'   resolves through it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Joins each list into one text and compares it with the table; changes a
'   returned array, then reads the table again
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   CORE_Calendars.CalendarList, CORE_Calendars.AliasList, TEST_Harness
'
' NOTES
'   tests/test_calendar_reference.py compares the module's table with the data
'   contract's
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseCodesTable"

    Dim Table           As Variant  'A returned list

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "codes-table"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'The six calendars with their descriptions, NONE last
        TEST_Harness.AssertEqualText "calendars", _
            "EUTA=TARGET settlement days, euro area;" & _
            "USNY=New York banking days, on the Federal Reserve holiday schedule;" & _
            "USGS=U.S. Government Securities business days, on SIFMA's recommendations;" & _
            "NYSE=New York Stock Exchange business days;" & _
            "GBLO=London banking days, on the bank holidays of England and Wales;" & _
            "NONE=No holidays: only the weekend closes a day", _
            TableText(CORE_Calendars.CalendarList())
    'The seven aliases with their codes
        TEST_Harness.AssertEqualText "aliases", _
            "TARGET=EUTA;TARGET2=EUTA;T2=EUTA;FED=USNY;SIFMA=USGS;XNYS=NYSE;LONDON=GBLO", _
            TableText(CORE_Calendars.AliasList())
    'A changed copy leaves the next call unchanged
        Table = CORE_Calendars.CalendarList()
        Table(1, 1) = "CHANGED"
        Table = CORE_Calendars.CalendarList()
        TEST_Harness.AssertEqualText "new-array", "EUTA", Table(1, 1)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseResolve()

'
'------------------------------------------------------------------------------
'                        CHECK THE RESOLUTION OF CODES
'------------------------------------------------------------------------------
' PURPOSE
'   Each code and alias resolves to its code without letter case or blanks
'   around it; other text is CALENDAR_UNKNOWN. 19 assertions.
'
' WHY THIS EXISTS
'   DATA_CONTRACT.md, Calendar codes: one table, compared without letter case
'   after removing blanks before and after
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Resolves the six codes and the seven aliases in mixed case with blanks,
'   then six texts that name no calendar
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   ResolveText, TEST_Harness
'
' NOTES
'   Codes joined with "+" are split by the calendar argument's parser, so one
'   joined text is unknown here
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseResolve"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "resolve"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'The codes, in any letter case and with blanks around
        TEST_Harness.AssertEqualText "EUTA", "EUTA", ResolveText("EUTA")
        TEST_Harness.AssertEqualText "usny", "USNY", ResolveText("usny")
        TEST_Harness.AssertEqualText "UsGs", "USGS", ResolveText(" UsGs ")
        TEST_Harness.AssertEqualText "nyse", "NYSE", ResolveText("nyse" & vbTab)
        TEST_Harness.AssertEqualText "GBLO", "GBLO", ResolveText("GBLO")
        TEST_Harness.AssertEqualText "none", "NONE", ResolveText("none")
    'The aliases
        TEST_Harness.AssertEqualText "target", "EUTA", ResolveText("target")
        TEST_Harness.AssertEqualText "TARGET2", "EUTA", ResolveText("TARGET2")
        TEST_Harness.AssertEqualText "t2", "EUTA", ResolveText("  t2")
        TEST_Harness.AssertEqualText "Fed", "USNY", ResolveText("Fed")
        TEST_Harness.AssertEqualText "sifma", "USGS", ResolveText("sifma")
        TEST_Harness.AssertEqualText "XNYS", "NYSE", ResolveText("XNYS ")
        TEST_Harness.AssertEqualText "London", "GBLO", ResolveText("London")
    'Text that names no calendar
        TEST_Harness.AssertEqualText "empty", "!CALENDAR_UNKNOWN", ResolveText(vbNullString)
        TEST_Harness.AssertEqualText "blanks", "!CALENDAR_UNKNOWN", ResolveText("   ")
        TEST_Harness.AssertEqualText "currency", "!CALENDAR_UNKNOWN", ResolveText("EUR")
        TEST_Harness.AssertEqualText "joined", "!CALENDAR_UNKNOWN", ResolveText("EUTA+USNY")
        TEST_Harness.AssertEqualText "inner-blank", "!CALENDAR_UNKNOWN", ResolveText("TARGET 2")
        TEST_Harness.AssertEqualText "longer", "!CALENDAR_UNKNOWN", ResolveText("XNYS2")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseEaster()

'
'------------------------------------------------------------------------------
'                      CHECK EASTER IN EVERY COVERED YEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Easter Sunday of each year from 2000 to 2199. 200 assertions.
'
' WHY THIS EXISTS
'   Good Friday and Easter Monday follow Easter, in four of the calendars
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares each year's Easter Sunday with its date as a month-day pair
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   CORE_Calendars.EasterSunday, MonthDay, TEST_Harness
'
' NOTES
'   2000 to 2099 are the U.S. Census Bureau's table (SRC-55); 2100 to 2199
'   are the reference's
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseEaster"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "easter"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each year from 2000
        TEST_Harness.AssertEqualText "easter-2000", "04-23", MonthDay(CORE_Calendars.EasterSunday(2000))
        TEST_Harness.AssertEqualText "easter-2001", "04-15", MonthDay(CORE_Calendars.EasterSunday(2001))
        TEST_Harness.AssertEqualText "easter-2002", "03-31", MonthDay(CORE_Calendars.EasterSunday(2002))
        TEST_Harness.AssertEqualText "easter-2003", "04-20", MonthDay(CORE_Calendars.EasterSunday(2003))
        TEST_Harness.AssertEqualText "easter-2004", "04-11", MonthDay(CORE_Calendars.EasterSunday(2004))
        TEST_Harness.AssertEqualText "easter-2005", "03-27", MonthDay(CORE_Calendars.EasterSunday(2005))
        TEST_Harness.AssertEqualText "easter-2006", "04-16", MonthDay(CORE_Calendars.EasterSunday(2006))
        TEST_Harness.AssertEqualText "easter-2007", "04-08", MonthDay(CORE_Calendars.EasterSunday(2007))
        TEST_Harness.AssertEqualText "easter-2008", "03-23", MonthDay(CORE_Calendars.EasterSunday(2008))
        TEST_Harness.AssertEqualText "easter-2009", "04-12", MonthDay(CORE_Calendars.EasterSunday(2009))
        TEST_Harness.AssertEqualText "easter-2010", "04-04", MonthDay(CORE_Calendars.EasterSunday(2010))
        TEST_Harness.AssertEqualText "easter-2011", "04-24", MonthDay(CORE_Calendars.EasterSunday(2011))
        TEST_Harness.AssertEqualText "easter-2012", "04-08", MonthDay(CORE_Calendars.EasterSunday(2012))
        TEST_Harness.AssertEqualText "easter-2013", "03-31", MonthDay(CORE_Calendars.EasterSunday(2013))
        TEST_Harness.AssertEqualText "easter-2014", "04-20", MonthDay(CORE_Calendars.EasterSunday(2014))
        TEST_Harness.AssertEqualText "easter-2015", "04-05", MonthDay(CORE_Calendars.EasterSunday(2015))
        TEST_Harness.AssertEqualText "easter-2016", "03-27", MonthDay(CORE_Calendars.EasterSunday(2016))
        TEST_Harness.AssertEqualText "easter-2017", "04-16", MonthDay(CORE_Calendars.EasterSunday(2017))
        TEST_Harness.AssertEqualText "easter-2018", "04-01", MonthDay(CORE_Calendars.EasterSunday(2018))
        TEST_Harness.AssertEqualText "easter-2019", "04-21", MonthDay(CORE_Calendars.EasterSunday(2019))
        TEST_Harness.AssertEqualText "easter-2020", "04-12", MonthDay(CORE_Calendars.EasterSunday(2020))
        TEST_Harness.AssertEqualText "easter-2021", "04-04", MonthDay(CORE_Calendars.EasterSunday(2021))
        TEST_Harness.AssertEqualText "easter-2022", "04-17", MonthDay(CORE_Calendars.EasterSunday(2022))
        TEST_Harness.AssertEqualText "easter-2023", "04-09", MonthDay(CORE_Calendars.EasterSunday(2023))
        TEST_Harness.AssertEqualText "easter-2024", "03-31", MonthDay(CORE_Calendars.EasterSunday(2024))
        TEST_Harness.AssertEqualText "easter-2025", "04-20", MonthDay(CORE_Calendars.EasterSunday(2025))
        TEST_Harness.AssertEqualText "easter-2026", "04-05", MonthDay(CORE_Calendars.EasterSunday(2026))
        TEST_Harness.AssertEqualText "easter-2027", "03-28", MonthDay(CORE_Calendars.EasterSunday(2027))
        TEST_Harness.AssertEqualText "easter-2028", "04-16", MonthDay(CORE_Calendars.EasterSunday(2028))
        TEST_Harness.AssertEqualText "easter-2029", "04-01", MonthDay(CORE_Calendars.EasterSunday(2029))
        TEST_Harness.AssertEqualText "easter-2030", "04-21", MonthDay(CORE_Calendars.EasterSunday(2030))
        TEST_Harness.AssertEqualText "easter-2031", "04-13", MonthDay(CORE_Calendars.EasterSunday(2031))
        TEST_Harness.AssertEqualText "easter-2032", "03-28", MonthDay(CORE_Calendars.EasterSunday(2032))
        TEST_Harness.AssertEqualText "easter-2033", "04-17", MonthDay(CORE_Calendars.EasterSunday(2033))
        TEST_Harness.AssertEqualText "easter-2034", "04-09", MonthDay(CORE_Calendars.EasterSunday(2034))
        TEST_Harness.AssertEqualText "easter-2035", "03-25", MonthDay(CORE_Calendars.EasterSunday(2035))
        TEST_Harness.AssertEqualText "easter-2036", "04-13", MonthDay(CORE_Calendars.EasterSunday(2036))
        TEST_Harness.AssertEqualText "easter-2037", "04-05", MonthDay(CORE_Calendars.EasterSunday(2037))
        TEST_Harness.AssertEqualText "easter-2038", "04-25", MonthDay(CORE_Calendars.EasterSunday(2038))
        TEST_Harness.AssertEqualText "easter-2039", "04-10", MonthDay(CORE_Calendars.EasterSunday(2039))
        TEST_Harness.AssertEqualText "easter-2040", "04-01", MonthDay(CORE_Calendars.EasterSunday(2040))
        TEST_Harness.AssertEqualText "easter-2041", "04-21", MonthDay(CORE_Calendars.EasterSunday(2041))
        TEST_Harness.AssertEqualText "easter-2042", "04-06", MonthDay(CORE_Calendars.EasterSunday(2042))
        TEST_Harness.AssertEqualText "easter-2043", "03-29", MonthDay(CORE_Calendars.EasterSunday(2043))
        TEST_Harness.AssertEqualText "easter-2044", "04-17", MonthDay(CORE_Calendars.EasterSunday(2044))
        TEST_Harness.AssertEqualText "easter-2045", "04-09", MonthDay(CORE_Calendars.EasterSunday(2045))
        TEST_Harness.AssertEqualText "easter-2046", "03-25", MonthDay(CORE_Calendars.EasterSunday(2046))
        TEST_Harness.AssertEqualText "easter-2047", "04-14", MonthDay(CORE_Calendars.EasterSunday(2047))
        TEST_Harness.AssertEqualText "easter-2048", "04-05", MonthDay(CORE_Calendars.EasterSunday(2048))
        TEST_Harness.AssertEqualText "easter-2049", "04-18", MonthDay(CORE_Calendars.EasterSunday(2049))
        TEST_Harness.AssertEqualText "easter-2050", "04-10", MonthDay(CORE_Calendars.EasterSunday(2050))
        TEST_Harness.AssertEqualText "easter-2051", "04-02", MonthDay(CORE_Calendars.EasterSunday(2051))
        TEST_Harness.AssertEqualText "easter-2052", "04-21", MonthDay(CORE_Calendars.EasterSunday(2052))
        TEST_Harness.AssertEqualText "easter-2053", "04-06", MonthDay(CORE_Calendars.EasterSunday(2053))
        TEST_Harness.AssertEqualText "easter-2054", "03-29", MonthDay(CORE_Calendars.EasterSunday(2054))
        TEST_Harness.AssertEqualText "easter-2055", "04-18", MonthDay(CORE_Calendars.EasterSunday(2055))
        TEST_Harness.AssertEqualText "easter-2056", "04-02", MonthDay(CORE_Calendars.EasterSunday(2056))
        TEST_Harness.AssertEqualText "easter-2057", "04-22", MonthDay(CORE_Calendars.EasterSunday(2057))
        TEST_Harness.AssertEqualText "easter-2058", "04-14", MonthDay(CORE_Calendars.EasterSunday(2058))
        TEST_Harness.AssertEqualText "easter-2059", "03-30", MonthDay(CORE_Calendars.EasterSunday(2059))
        TEST_Harness.AssertEqualText "easter-2060", "04-18", MonthDay(CORE_Calendars.EasterSunday(2060))
        TEST_Harness.AssertEqualText "easter-2061", "04-10", MonthDay(CORE_Calendars.EasterSunday(2061))
        TEST_Harness.AssertEqualText "easter-2062", "03-26", MonthDay(CORE_Calendars.EasterSunday(2062))
        TEST_Harness.AssertEqualText "easter-2063", "04-15", MonthDay(CORE_Calendars.EasterSunday(2063))
        TEST_Harness.AssertEqualText "easter-2064", "04-06", MonthDay(CORE_Calendars.EasterSunday(2064))
        TEST_Harness.AssertEqualText "easter-2065", "03-29", MonthDay(CORE_Calendars.EasterSunday(2065))
        TEST_Harness.AssertEqualText "easter-2066", "04-11", MonthDay(CORE_Calendars.EasterSunday(2066))
        TEST_Harness.AssertEqualText "easter-2067", "04-03", MonthDay(CORE_Calendars.EasterSunday(2067))
        TEST_Harness.AssertEqualText "easter-2068", "04-22", MonthDay(CORE_Calendars.EasterSunday(2068))
        TEST_Harness.AssertEqualText "easter-2069", "04-14", MonthDay(CORE_Calendars.EasterSunday(2069))
        TEST_Harness.AssertEqualText "easter-2070", "03-30", MonthDay(CORE_Calendars.EasterSunday(2070))
        TEST_Harness.AssertEqualText "easter-2071", "04-19", MonthDay(CORE_Calendars.EasterSunday(2071))
        TEST_Harness.AssertEqualText "easter-2072", "04-10", MonthDay(CORE_Calendars.EasterSunday(2072))
        TEST_Harness.AssertEqualText "easter-2073", "03-26", MonthDay(CORE_Calendars.EasterSunday(2073))
        TEST_Harness.AssertEqualText "easter-2074", "04-15", MonthDay(CORE_Calendars.EasterSunday(2074))
        TEST_Harness.AssertEqualText "easter-2075", "04-07", MonthDay(CORE_Calendars.EasterSunday(2075))
        TEST_Harness.AssertEqualText "easter-2076", "04-19", MonthDay(CORE_Calendars.EasterSunday(2076))
        TEST_Harness.AssertEqualText "easter-2077", "04-11", MonthDay(CORE_Calendars.EasterSunday(2077))
        TEST_Harness.AssertEqualText "easter-2078", "04-03", MonthDay(CORE_Calendars.EasterSunday(2078))
        TEST_Harness.AssertEqualText "easter-2079", "04-23", MonthDay(CORE_Calendars.EasterSunday(2079))
        TEST_Harness.AssertEqualText "easter-2080", "04-07", MonthDay(CORE_Calendars.EasterSunday(2080))
        TEST_Harness.AssertEqualText "easter-2081", "03-30", MonthDay(CORE_Calendars.EasterSunday(2081))
        TEST_Harness.AssertEqualText "easter-2082", "04-19", MonthDay(CORE_Calendars.EasterSunday(2082))
        TEST_Harness.AssertEqualText "easter-2083", "04-04", MonthDay(CORE_Calendars.EasterSunday(2083))
        TEST_Harness.AssertEqualText "easter-2084", "03-26", MonthDay(CORE_Calendars.EasterSunday(2084))
        TEST_Harness.AssertEqualText "easter-2085", "04-15", MonthDay(CORE_Calendars.EasterSunday(2085))
        TEST_Harness.AssertEqualText "easter-2086", "03-31", MonthDay(CORE_Calendars.EasterSunday(2086))
        TEST_Harness.AssertEqualText "easter-2087", "04-20", MonthDay(CORE_Calendars.EasterSunday(2087))
        TEST_Harness.AssertEqualText "easter-2088", "04-11", MonthDay(CORE_Calendars.EasterSunday(2088))
        TEST_Harness.AssertEqualText "easter-2089", "04-03", MonthDay(CORE_Calendars.EasterSunday(2089))
        TEST_Harness.AssertEqualText "easter-2090", "04-16", MonthDay(CORE_Calendars.EasterSunday(2090))
        TEST_Harness.AssertEqualText "easter-2091", "04-08", MonthDay(CORE_Calendars.EasterSunday(2091))
        TEST_Harness.AssertEqualText "easter-2092", "03-30", MonthDay(CORE_Calendars.EasterSunday(2092))
        TEST_Harness.AssertEqualText "easter-2093", "04-12", MonthDay(CORE_Calendars.EasterSunday(2093))
        TEST_Harness.AssertEqualText "easter-2094", "04-04", MonthDay(CORE_Calendars.EasterSunday(2094))
        TEST_Harness.AssertEqualText "easter-2095", "04-24", MonthDay(CORE_Calendars.EasterSunday(2095))
        TEST_Harness.AssertEqualText "easter-2096", "04-15", MonthDay(CORE_Calendars.EasterSunday(2096))
        TEST_Harness.AssertEqualText "easter-2097", "03-31", MonthDay(CORE_Calendars.EasterSunday(2097))
        TEST_Harness.AssertEqualText "easter-2098", "04-20", MonthDay(CORE_Calendars.EasterSunday(2098))
        TEST_Harness.AssertEqualText "easter-2099", "04-12", MonthDay(CORE_Calendars.EasterSunday(2099))
        TEST_Harness.AssertEqualText "easter-2100", "03-28", MonthDay(CORE_Calendars.EasterSunday(2100))
        TEST_Harness.AssertEqualText "easter-2101", "04-17", MonthDay(CORE_Calendars.EasterSunday(2101))
        TEST_Harness.AssertEqualText "easter-2102", "04-09", MonthDay(CORE_Calendars.EasterSunday(2102))
        TEST_Harness.AssertEqualText "easter-2103", "03-25", MonthDay(CORE_Calendars.EasterSunday(2103))
        TEST_Harness.AssertEqualText "easter-2104", "04-13", MonthDay(CORE_Calendars.EasterSunday(2104))
        TEST_Harness.AssertEqualText "easter-2105", "04-05", MonthDay(CORE_Calendars.EasterSunday(2105))
        TEST_Harness.AssertEqualText "easter-2106", "04-18", MonthDay(CORE_Calendars.EasterSunday(2106))
        TEST_Harness.AssertEqualText "easter-2107", "04-10", MonthDay(CORE_Calendars.EasterSunday(2107))
        TEST_Harness.AssertEqualText "easter-2108", "04-01", MonthDay(CORE_Calendars.EasterSunday(2108))
        TEST_Harness.AssertEqualText "easter-2109", "04-21", MonthDay(CORE_Calendars.EasterSunday(2109))
        TEST_Harness.AssertEqualText "easter-2110", "04-06", MonthDay(CORE_Calendars.EasterSunday(2110))
        TEST_Harness.AssertEqualText "easter-2111", "03-29", MonthDay(CORE_Calendars.EasterSunday(2111))
        TEST_Harness.AssertEqualText "easter-2112", "04-17", MonthDay(CORE_Calendars.EasterSunday(2112))
        TEST_Harness.AssertEqualText "easter-2113", "04-02", MonthDay(CORE_Calendars.EasterSunday(2113))
        TEST_Harness.AssertEqualText "easter-2114", "04-22", MonthDay(CORE_Calendars.EasterSunday(2114))
        TEST_Harness.AssertEqualText "easter-2115", "04-14", MonthDay(CORE_Calendars.EasterSunday(2115))
        TEST_Harness.AssertEqualText "easter-2116", "03-29", MonthDay(CORE_Calendars.EasterSunday(2116))
        TEST_Harness.AssertEqualText "easter-2117", "04-18", MonthDay(CORE_Calendars.EasterSunday(2117))
        TEST_Harness.AssertEqualText "easter-2118", "04-10", MonthDay(CORE_Calendars.EasterSunday(2118))
        TEST_Harness.AssertEqualText "easter-2119", "03-26", MonthDay(CORE_Calendars.EasterSunday(2119))
        TEST_Harness.AssertEqualText "easter-2120", "04-14", MonthDay(CORE_Calendars.EasterSunday(2120))
        TEST_Harness.AssertEqualText "easter-2121", "04-06", MonthDay(CORE_Calendars.EasterSunday(2121))
        TEST_Harness.AssertEqualText "easter-2122", "03-29", MonthDay(CORE_Calendars.EasterSunday(2122))
        TEST_Harness.AssertEqualText "easter-2123", "04-11", MonthDay(CORE_Calendars.EasterSunday(2123))
        TEST_Harness.AssertEqualText "easter-2124", "04-02", MonthDay(CORE_Calendars.EasterSunday(2124))
        TEST_Harness.AssertEqualText "easter-2125", "04-22", MonthDay(CORE_Calendars.EasterSunday(2125))
        TEST_Harness.AssertEqualText "easter-2126", "04-14", MonthDay(CORE_Calendars.EasterSunday(2126))
        TEST_Harness.AssertEqualText "easter-2127", "03-30", MonthDay(CORE_Calendars.EasterSunday(2127))
        TEST_Harness.AssertEqualText "easter-2128", "04-18", MonthDay(CORE_Calendars.EasterSunday(2128))
        TEST_Harness.AssertEqualText "easter-2129", "04-10", MonthDay(CORE_Calendars.EasterSunday(2129))
        TEST_Harness.AssertEqualText "easter-2130", "03-26", MonthDay(CORE_Calendars.EasterSunday(2130))
        TEST_Harness.AssertEqualText "easter-2131", "04-15", MonthDay(CORE_Calendars.EasterSunday(2131))
        TEST_Harness.AssertEqualText "easter-2132", "04-06", MonthDay(CORE_Calendars.EasterSunday(2132))
        TEST_Harness.AssertEqualText "easter-2133", "04-19", MonthDay(CORE_Calendars.EasterSunday(2133))
        TEST_Harness.AssertEqualText "easter-2134", "04-11", MonthDay(CORE_Calendars.EasterSunday(2134))
        TEST_Harness.AssertEqualText "easter-2135", "04-03", MonthDay(CORE_Calendars.EasterSunday(2135))
        TEST_Harness.AssertEqualText "easter-2136", "04-22", MonthDay(CORE_Calendars.EasterSunday(2136))
        TEST_Harness.AssertEqualText "easter-2137", "04-07", MonthDay(CORE_Calendars.EasterSunday(2137))
        TEST_Harness.AssertEqualText "easter-2138", "03-30", MonthDay(CORE_Calendars.EasterSunday(2138))
        TEST_Harness.AssertEqualText "easter-2139", "04-19", MonthDay(CORE_Calendars.EasterSunday(2139))
        TEST_Harness.AssertEqualText "easter-2140", "04-03", MonthDay(CORE_Calendars.EasterSunday(2140))
        TEST_Harness.AssertEqualText "easter-2141", "03-26", MonthDay(CORE_Calendars.EasterSunday(2141))
        TEST_Harness.AssertEqualText "easter-2142", "04-15", MonthDay(CORE_Calendars.EasterSunday(2142))
        TEST_Harness.AssertEqualText "easter-2143", "03-31", MonthDay(CORE_Calendars.EasterSunday(2143))
        TEST_Harness.AssertEqualText "easter-2144", "04-19", MonthDay(CORE_Calendars.EasterSunday(2144))
        TEST_Harness.AssertEqualText "easter-2145", "04-11", MonthDay(CORE_Calendars.EasterSunday(2145))
        TEST_Harness.AssertEqualText "easter-2146", "04-03", MonthDay(CORE_Calendars.EasterSunday(2146))
        TEST_Harness.AssertEqualText "easter-2147", "04-16", MonthDay(CORE_Calendars.EasterSunday(2147))
        TEST_Harness.AssertEqualText "easter-2148", "04-07", MonthDay(CORE_Calendars.EasterSunday(2148))
        TEST_Harness.AssertEqualText "easter-2149", "03-30", MonthDay(CORE_Calendars.EasterSunday(2149))
        TEST_Harness.AssertEqualText "easter-2150", "04-12", MonthDay(CORE_Calendars.EasterSunday(2150))
        TEST_Harness.AssertEqualText "easter-2151", "04-04", MonthDay(CORE_Calendars.EasterSunday(2151))
        TEST_Harness.AssertEqualText "easter-2152", "04-23", MonthDay(CORE_Calendars.EasterSunday(2152))
        TEST_Harness.AssertEqualText "easter-2153", "04-15", MonthDay(CORE_Calendars.EasterSunday(2153))
        TEST_Harness.AssertEqualText "easter-2154", "03-31", MonthDay(CORE_Calendars.EasterSunday(2154))
        TEST_Harness.AssertEqualText "easter-2155", "04-20", MonthDay(CORE_Calendars.EasterSunday(2155))
        TEST_Harness.AssertEqualText "easter-2156", "04-11", MonthDay(CORE_Calendars.EasterSunday(2156))
        TEST_Harness.AssertEqualText "easter-2157", "03-27", MonthDay(CORE_Calendars.EasterSunday(2157))
        TEST_Harness.AssertEqualText "easter-2158", "04-16", MonthDay(CORE_Calendars.EasterSunday(2158))
        TEST_Harness.AssertEqualText "easter-2159", "04-08", MonthDay(CORE_Calendars.EasterSunday(2159))
        TEST_Harness.AssertEqualText "easter-2160", "03-23", MonthDay(CORE_Calendars.EasterSunday(2160))
        TEST_Harness.AssertEqualText "easter-2161", "04-12", MonthDay(CORE_Calendars.EasterSunday(2161))
        TEST_Harness.AssertEqualText "easter-2162", "04-04", MonthDay(CORE_Calendars.EasterSunday(2162))
        TEST_Harness.AssertEqualText "easter-2163", "04-24", MonthDay(CORE_Calendars.EasterSunday(2163))
        TEST_Harness.AssertEqualText "easter-2164", "04-08", MonthDay(CORE_Calendars.EasterSunday(2164))
        TEST_Harness.AssertEqualText "easter-2165", "03-31", MonthDay(CORE_Calendars.EasterSunday(2165))
        TEST_Harness.AssertEqualText "easter-2166", "04-20", MonthDay(CORE_Calendars.EasterSunday(2166))
        TEST_Harness.AssertEqualText "easter-2167", "04-05", MonthDay(CORE_Calendars.EasterSunday(2167))
        TEST_Harness.AssertEqualText "easter-2168", "03-27", MonthDay(CORE_Calendars.EasterSunday(2168))
        TEST_Harness.AssertEqualText "easter-2169", "04-16", MonthDay(CORE_Calendars.EasterSunday(2169))
        TEST_Harness.AssertEqualText "easter-2170", "04-01", MonthDay(CORE_Calendars.EasterSunday(2170))
        TEST_Harness.AssertEqualText "easter-2171", "04-21", MonthDay(CORE_Calendars.EasterSunday(2171))
        TEST_Harness.AssertEqualText "easter-2172", "04-12", MonthDay(CORE_Calendars.EasterSunday(2172))
        TEST_Harness.AssertEqualText "easter-2173", "04-04", MonthDay(CORE_Calendars.EasterSunday(2173))
        TEST_Harness.AssertEqualText "easter-2174", "04-17", MonthDay(CORE_Calendars.EasterSunday(2174))
        TEST_Harness.AssertEqualText "easter-2175", "04-09", MonthDay(CORE_Calendars.EasterSunday(2175))
        TEST_Harness.AssertEqualText "easter-2176", "03-31", MonthDay(CORE_Calendars.EasterSunday(2176))
        TEST_Harness.AssertEqualText "easter-2177", "04-20", MonthDay(CORE_Calendars.EasterSunday(2177))
        TEST_Harness.AssertEqualText "easter-2178", "04-05", MonthDay(CORE_Calendars.EasterSunday(2178))
        TEST_Harness.AssertEqualText "easter-2179", "03-28", MonthDay(CORE_Calendars.EasterSunday(2179))
        TEST_Harness.AssertEqualText "easter-2180", "04-16", MonthDay(CORE_Calendars.EasterSunday(2180))
        TEST_Harness.AssertEqualText "easter-2181", "04-01", MonthDay(CORE_Calendars.EasterSunday(2181))
        TEST_Harness.AssertEqualText "easter-2182", "04-21", MonthDay(CORE_Calendars.EasterSunday(2182))
        TEST_Harness.AssertEqualText "easter-2183", "04-13", MonthDay(CORE_Calendars.EasterSunday(2183))
        TEST_Harness.AssertEqualText "easter-2184", "03-28", MonthDay(CORE_Calendars.EasterSunday(2184))
        TEST_Harness.AssertEqualText "easter-2185", "04-17", MonthDay(CORE_Calendars.EasterSunday(2185))
        TEST_Harness.AssertEqualText "easter-2186", "04-09", MonthDay(CORE_Calendars.EasterSunday(2186))
        TEST_Harness.AssertEqualText "easter-2187", "03-25", MonthDay(CORE_Calendars.EasterSunday(2187))
        TEST_Harness.AssertEqualText "easter-2188", "04-13", MonthDay(CORE_Calendars.EasterSunday(2188))
        TEST_Harness.AssertEqualText "easter-2189", "04-05", MonthDay(CORE_Calendars.EasterSunday(2189))
        TEST_Harness.AssertEqualText "easter-2190", "04-25", MonthDay(CORE_Calendars.EasterSunday(2190))
        TEST_Harness.AssertEqualText "easter-2191", "04-10", MonthDay(CORE_Calendars.EasterSunday(2191))
        TEST_Harness.AssertEqualText "easter-2192", "04-01", MonthDay(CORE_Calendars.EasterSunday(2192))
        TEST_Harness.AssertEqualText "easter-2193", "04-21", MonthDay(CORE_Calendars.EasterSunday(2193))
        TEST_Harness.AssertEqualText "easter-2194", "04-06", MonthDay(CORE_Calendars.EasterSunday(2194))
        TEST_Harness.AssertEqualText "easter-2195", "03-29", MonthDay(CORE_Calendars.EasterSunday(2195))
        TEST_Harness.AssertEqualText "easter-2196", "04-17", MonthDay(CORE_Calendars.EasterSunday(2196))
        TEST_Harness.AssertEqualText "easter-2197", "04-09", MonthDay(CORE_Calendars.EasterSunday(2197))
        TEST_Harness.AssertEqualText "easter-2198", "03-25", MonthDay(CORE_Calendars.EasterSunday(2198))
        TEST_Harness.AssertEqualText "easter-2199", "04-14", MonthDay(CORE_Calendars.EasterSunday(2199))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CasePublishedLists()

'
'------------------------------------------------------------------------------
'                      CHECK THE LISTS OF THE PUBLISHERS
'------------------------------------------------------------------------------
' PURPOSE
'   The weekdays each calendar closes equal its publisher's list, for every
'   year the publisher lists. 29 assertions.
'
' WHY THIS EXISTS
'   The publishers' lists are the published values that validate CALC-11
'   (CALENDARS.md, Validation)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares the closed weekdays of each year, as month-day pairs, with the
'   list
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   ListText, TEST_Harness
'
' NOTES
'   A publisher lists the weekdays it closes, so a holiday on a weekend is
'   compared through its substitute day only
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.CasePublishedLists"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "published-lists"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'SRC-42, gov.uk bank-holidays.json, england-and-wales.events
        TEST_Harness.AssertEqualText "GBLO-2021", "01-01 04-02 04-05 05-03 05-31 08-30 12-27 12-28", _
            ListText("GBLO", 2021, True)
        TEST_Harness.AssertEqualText "GBLO-2022", "01-03 04-15 04-18 05-02 06-02 06-03 08-29 09-19 12-26 12-27", _
            ListText("GBLO", 2022, True)
        TEST_Harness.AssertEqualText "GBLO-2023", "01-02 04-07 04-10 05-01 05-08 05-29 08-28 12-25 12-26", _
            ListText("GBLO", 2023, True)
        TEST_Harness.AssertEqualText "GBLO-2024", "01-01 03-29 04-01 05-06 05-27 08-26 12-25 12-26", _
            ListText("GBLO", 2024, True)
        TEST_Harness.AssertEqualText "GBLO-2025", "01-01 04-18 04-21 05-05 05-26 08-25 12-25 12-26", _
            ListText("GBLO", 2025, True)
        TEST_Harness.AssertEqualText "GBLO-2026", "01-01 04-03 04-06 05-04 05-25 08-31 12-25 12-28", _
            ListText("GBLO", 2026, True)
        TEST_Harness.AssertEqualText "GBLO-2027", "01-01 03-26 03-29 05-03 05-31 08-30 12-27 12-28", _
            ListText("GBLO", 2027, True)
        TEST_Harness.AssertEqualText "GBLO-2028", "01-03 04-14 04-17 05-01 05-29 08-28 12-25 12-26", _
            ListText("GBLO", 2028, True)
        TEST_Harness.AssertEqualText "GBLO-2029", "01-01 03-30 04-02 05-07 05-28 08-27 12-25 12-26", _
            ListText("GBLO", 2029, True)
    'SRC-19, Federal Reserve K.8 table and its footnotes
        TEST_Harness.AssertEqualText "USNY-2026", "01-01 01-19 02-16 05-25 06-19 09-07 10-12 11-11 11-26 12-25", _
            ListText("USNY", 2026, True)
        TEST_Harness.AssertEqualText "USNY-2027", "01-01 01-18 02-15 05-31 07-05 09-06 10-11 11-11 11-25", _
            ListText("USNY", 2027, True)
        TEST_Harness.AssertEqualText "USNY-2028", "01-17 02-21 05-29 06-19 07-04 09-04 10-09 11-23 12-25", _
            ListText("USNY", 2028, True)
        TEST_Harness.AssertEqualText "USNY-2029", "01-01 01-15 02-19 05-28 06-19 07-04 09-03 10-08 11-12 11-22 12-25", _
            ListText("USNY", 2029, True)
        TEST_Harness.AssertEqualText "USNY-2030", "01-01 01-21 02-18 05-27 06-19 07-04 09-02 10-14 11-11 11-28 12-25", _
            ListText("USNY", 2030, True)
    'SRC-33, NYSE Holidays and Trading Hours, Market Holidays table
        TEST_Harness.AssertEqualText "NYSE-2026", "01-01 01-19 02-16 04-03 05-25 06-19 07-03 09-07 11-26 12-25", _
            ListText("NYSE", 2026, True)
        TEST_Harness.AssertEqualText "NYSE-2027", "01-01 01-18 02-15 03-26 05-31 06-18 07-05 09-06 11-25 12-24", _
            ListText("NYSE", 2027, True)
        TEST_Harness.AssertEqualText "NYSE-2028", "01-17 02-21 04-14 05-29 06-19 07-04 09-04 11-23 12-25", _
            ListText("NYSE", 2028, True)
    'SRC-25, SIFMA U.S. Holiday Archive, 2015 to 2025; SRC-24, 2026
        TEST_Harness.AssertEqualText "USGS-2015", "01-01 01-19 02-16 05-25 07-03 09-07 10-12 11-11 11-26 12-25", _
            ListText("USGS", 2015, True)
        TEST_Harness.AssertEqualText "USGS-2016", "01-01 01-18 02-15 03-25 05-30 07-04 09-05 10-10 11-11 11-24 12-26", _
            ListText("USGS", 2016, True)
        TEST_Harness.AssertEqualText "USGS-2017", "01-02 01-16 02-20 04-14 05-29 07-04 09-04 10-09 11-23 12-25", _
            ListText("USGS", 2017, True)
        TEST_Harness.AssertEqualText "USGS-2018", "01-01 01-15 02-19 03-30 05-28 07-04 09-03 10-08 11-12 11-22 12-05 12-25", _
            ListText("USGS", 2018, True)
        TEST_Harness.AssertEqualText "USGS-2019", "01-01 01-21 02-18 04-19 05-27 07-04 09-02 10-14 11-11 11-28 12-25", _
            ListText("USGS", 2019, True)
        TEST_Harness.AssertEqualText "USGS-2020", "01-01 01-20 02-17 04-10 05-25 07-03 09-07 10-12 11-11 11-26 12-25", _
            ListText("USGS", 2020, True)
        TEST_Harness.AssertEqualText "USGS-2021", "01-01 01-18 02-15 05-31 07-05 09-06 10-11 11-11 11-25 12-24", _
            ListText("USGS", 2021, True)
        TEST_Harness.AssertEqualText "USGS-2022", "01-17 02-21 04-15 05-30 06-20 07-04 09-05 10-10 11-11 11-24 12-26", _
            ListText("USGS", 2022, True)
        TEST_Harness.AssertEqualText "USGS-2023", "01-02 01-16 02-20 05-29 06-19 07-04 09-04 10-09 11-23 12-25", _
            ListText("USGS", 2023, True)
        TEST_Harness.AssertEqualText "USGS-2024", "01-01 01-15 02-19 03-29 05-27 06-19 07-04 09-02 10-14 11-11 11-28 12-25", _
            ListText("USGS", 2024, True)
        TEST_Harness.AssertEqualText "USGS-2025", "01-01 01-20 02-17 04-18 05-26 06-19 07-04 09-01 10-13 11-11 11-27 12-25", _
            ListText("USGS", 2025, True)
        TEST_Harness.AssertEqualText "USGS-2026", "01-01 01-19 02-16 05-25 06-19 07-03 09-07 10-12 11-11 11-26 12-25", _
            ListText("USGS", 2026, True)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseYearLists()

'
'------------------------------------------------------------------------------
'                    CHECK THE FULL LISTS OF BOUNDARY YEARS
'------------------------------------------------------------------------------
' PURPOSE
'   Every closed day of a year, weekend days included, with its name, for the
'   years where a rule or an exception acts. 42 assertions.
'
' WHY THIS EXISTS
'   The boundary cases of the business-day coverage: each observance rule on a
'   Saturday and a Sunday, the Christmas and Boxing Day substitutions, New
'   Year's Day on a Saturday, the first year of Juneteenth, every exception
'   with the days around it, and the first and last covered years
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares each year's list, as month-day pairs with names, with the
'   reference's
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   ListText, TEST_Harness
'
' NOTES
'   - The years: EUTA 2000 (first), 2001 (exception), 2022 (Christmas on a
'     Sunday), 2199 (last); USNY 2018, 2021, 2022, 2025, 2027 (Board-only
'     closures open, Juneteenth, Saturday holidays not moved); USGS and NYSE
'     the years of their exceptions, New Year's Day on a Saturday (2011, 2022)
'     and Veterans Day on a Saturday (2017); GBLO the years of its exceptions,
'     2016 (Christmas on a Sunday), 2021 (on a Saturday) and 2199
'   - A full list holds every day of its year, so the days around an exception
'     are checked with it
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseYearLists"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "year-lists"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each calendar's boundary years
        TEST_Harness.AssertEqualText "EUTA-2000-list", _
            "01-01 New Year's Day;04-21 Good Friday;04-24 Easter Monday;" & _
            "05-01 Labour Day;12-25 Christmas Day;12-26 Boxing Day", _
            ListText("EUTA", 2000, False)
        TEST_Harness.AssertEqualText "EUTA-2001-list", _
            "01-01 New Year's Day;04-13 Good Friday;04-16 Easter Monday;" & _
            "05-01 Labour Day;12-25 Christmas Day;12-26 Boxing Day;" & _
            "12-31 Euro changeover closing day", _
            ListText("EUTA", 2001, False)
        TEST_Harness.AssertEqualText "EUTA-2022-list", _
            "01-01 New Year's Day;04-15 Good Friday;04-18 Easter Monday;" & _
            "05-01 Labour Day;12-25 Christmas Day;12-26 Boxing Day", _
            ListText("EUTA", 2022, False)
        TEST_Harness.AssertEqualText "EUTA-2199-list", _
            "01-01 New Year's Day;04-12 Good Friday;04-15 Easter Monday;" & _
            "05-01 Labour Day;12-25 Christmas Day;12-26 Boxing Day", _
            ListText("EUTA", 2199, False)
        TEST_Harness.AssertEqualText "USNY-2018-list", _
            "01-01 New Year's Day;01-15 Martin Luther King Jr. Day;" & _
            "02-19 Washington's Birthday;05-28 Memorial Day;07-04 Independence Day;" & _
            "09-03 Labor Day;10-08 Columbus Day;11-11 Veterans Day;" & _
            "11-12 Veterans Day (observed);11-22 Thanksgiving Day;" & _
            "12-25 Christmas Day", _
            ListText("USNY", 2018, False)
        TEST_Harness.AssertEqualText "USNY-2021-list", _
            "01-01 New Year's Day;01-18 Martin Luther King Jr. Day;" & _
            "02-15 Washington's Birthday;05-31 Memorial Day;07-04 Independence Day;" & _
            "07-05 Independence Day (observed);09-06 Labor Day;10-11 Columbus Day;" & _
            "11-11 Veterans Day;11-25 Thanksgiving Day;12-25 Christmas Day", _
            ListText("USNY", 2021, False)
        TEST_Harness.AssertEqualText "USNY-2022-list", _
            "01-01 New Year's Day;01-17 Martin Luther King Jr. Day;" & _
            "02-21 Washington's Birthday;05-30 Memorial Day;06-19 Juneteenth;" & _
            "06-20 Juneteenth (observed);07-04 Independence Day;09-05 Labor Day;" & _
            "10-10 Columbus Day;11-11 Veterans Day;11-24 Thanksgiving Day;" & _
            "12-25 Christmas Day;12-26 Christmas Day (observed)", _
            ListText("USNY", 2022, False)
        TEST_Harness.AssertEqualText "USNY-2025-list", _
            "01-01 New Year's Day;01-20 Martin Luther King Jr. Day;" & _
            "02-17 Washington's Birthday;05-26 Memorial Day;06-19 Juneteenth;" & _
            "07-04 Independence Day;09-01 Labor Day;10-13 Columbus Day;" & _
            "11-11 Veterans Day;11-27 Thanksgiving Day;12-25 Christmas Day", _
            ListText("USNY", 2025, False)
        TEST_Harness.AssertEqualText "USNY-2027-list", _
            "01-01 New Year's Day;01-18 Martin Luther King Jr. Day;" & _
            "02-15 Washington's Birthday;05-31 Memorial Day;06-19 Juneteenth;" & _
            "07-04 Independence Day;07-05 Independence Day (observed);" & _
            "09-06 Labor Day;10-11 Columbus Day;11-11 Veterans Day;" & _
            "11-25 Thanksgiving Day;12-25 Christmas Day", _
            ListText("USNY", 2027, False)
        TEST_Harness.AssertEqualText "USGS-2001-list", _
            "01-01 New Year's Day;01-15 Martin Luther King Jr. Day;" & _
            "02-19 Washington's Birthday;04-13 Good Friday;05-28 Memorial Day;" & _
            "07-04 Independence Day;09-03 Labor Day;09-11 Market closure;" & _
            "09-12 Market closure;10-08 Columbus Day;11-11 Veterans Day;" & _
            "11-12 Veterans Day (observed);11-22 Thanksgiving Day;" & _
            "12-25 Christmas Day", _
            ListText("USGS", 2001, False)
        TEST_Harness.AssertEqualText "USGS-2004-list", _
            "01-01 New Year's Day;01-19 Martin Luther King Jr. Day;" & _
            "02-16 Washington's Birthday;04-09 Good Friday;05-31 Memorial Day;" & _
            "06-11 National day of mourning;07-04 Independence Day;" & _
            "07-05 Independence Day (observed);09-06 Labor Day;10-11 Columbus Day;" & _
            "11-11 Veterans Day;11-25 Thanksgiving Day;" & _
            "12-24 Christmas Day (observed);12-25 Christmas Day", _
            ListText("USGS", 2004, False)
        TEST_Harness.AssertEqualText "USGS-2007-list", _
            "01-01 New Year's Day;01-15 Martin Luther King Jr. Day;" & _
            "02-19 Washington's Birthday;05-28 Memorial Day;07-04 Independence Day;" & _
            "09-03 Labor Day;10-08 Columbus Day;11-11 Veterans Day;" & _
            "11-12 Veterans Day (observed);11-22 Thanksgiving Day;" & _
            "12-25 Christmas Day", _
            ListText("USGS", 2007, False)
        TEST_Harness.AssertEqualText "USGS-2010-list", _
            "01-01 New Year's Day;01-18 Martin Luther King Jr. Day;" & _
            "02-15 Washington's Birthday;05-31 Memorial Day;07-04 Independence Day;" & _
            "07-05 Independence Day (observed);09-06 Labor Day;10-11 Columbus Day;" & _
            "11-11 Veterans Day;11-25 Thanksgiving Day;" & _
            "12-24 Christmas Day (observed);12-25 Christmas Day", _
            ListText("USGS", 2010, False)
        TEST_Harness.AssertEqualText "USGS-2011-list", _
            "01-01 New Year's Day;01-17 Martin Luther King Jr. Day;" & _
            "02-21 Washington's Birthday;04-22 Good Friday;05-30 Memorial Day;" & _
            "07-04 Independence Day;09-05 Labor Day;10-10 Columbus Day;" & _
            "11-11 Veterans Day;11-24 Thanksgiving Day;12-25 Christmas Day;" & _
            "12-26 Christmas Day (observed)", _
            ListText("USGS", 2011, False)
        TEST_Harness.AssertEqualText "USGS-2012-list", _
            "01-01 New Year's Day;01-02 New Year's Day (observed);" & _
            "01-16 Martin Luther King Jr. Day;02-20 Washington's Birthday;" & _
            "05-28 Memorial Day;07-04 Independence Day;09-03 Labor Day;" & _
            "10-08 Columbus Day;10-30 Hurricane Sandy;11-11 Veterans Day;" & _
            "11-12 Veterans Day (observed);11-22 Thanksgiving Day;" & _
            "12-25 Christmas Day", _
            ListText("USGS", 2012, False)
        TEST_Harness.AssertEqualText "USGS-2015-list", _
            "01-01 New Year's Day;01-19 Martin Luther King Jr. Day;" & _
            "02-16 Washington's Birthday;05-25 Memorial Day;" & _
            "07-03 Independence Day (observed);07-04 Independence Day;" & _
            "09-07 Labor Day;10-12 Columbus Day;11-11 Veterans Day;" & _
            "11-26 Thanksgiving Day;12-25 Christmas Day", _
            ListText("USGS", 2015, False)
        TEST_Harness.AssertEqualText "USGS-2017-list", _
            "01-01 New Year's Day;01-02 New Year's Day (observed);" & _
            "01-16 Martin Luther King Jr. Day;02-20 Washington's Birthday;" & _
            "04-14 Good Friday;05-29 Memorial Day;07-04 Independence Day;" & _
            "09-04 Labor Day;10-09 Columbus Day;11-11 Veterans Day;" & _
            "11-23 Thanksgiving Day;12-25 Christmas Day", _
            ListText("USGS", 2017, False)
        TEST_Harness.AssertEqualText "USGS-2018-list", _
            "01-01 New Year's Day;01-15 Martin Luther King Jr. Day;" & _
            "02-19 Washington's Birthday;03-30 Good Friday;05-28 Memorial Day;" & _
            "07-04 Independence Day;09-03 Labor Day;10-08 Columbus Day;" & _
            "11-11 Veterans Day;11-12 Veterans Day (observed);" & _
            "11-22 Thanksgiving Day;12-05 National day of mourning;" & _
            "12-25 Christmas Day", _
            ListText("USGS", 2018, False)
        TEST_Harness.AssertEqualText "USGS-2021-list", _
            "01-01 New Year's Day;01-18 Martin Luther King Jr. Day;" & _
            "02-15 Washington's Birthday;05-31 Memorial Day;07-04 Independence Day;" & _
            "07-05 Independence Day (observed);09-06 Labor Day;10-11 Columbus Day;" & _
            "11-11 Veterans Day;11-25 Thanksgiving Day;" & _
            "12-24 Christmas Day (observed);12-25 Christmas Day", _
            ListText("USGS", 2021, False)
        TEST_Harness.AssertEqualText "USGS-2022-list", _
            "01-01 New Year's Day;01-17 Martin Luther King Jr. Day;" & _
            "02-21 Washington's Birthday;04-15 Good Friday;05-30 Memorial Day;" & _
            "06-19 Juneteenth;06-20 Juneteenth (observed);07-04 Independence Day;" & _
            "09-05 Labor Day;10-10 Columbus Day;11-11 Veterans Day;" & _
            "11-24 Thanksgiving Day;12-25 Christmas Day;" & _
            "12-26 Christmas Day (observed)", _
            ListText("USGS", 2022, False)
        TEST_Harness.AssertEqualText "USGS-2023-list", _
            "01-01 New Year's Day;01-02 New Year's Day (observed);" & _
            "01-16 Martin Luther King Jr. Day;02-20 Washington's Birthday;" & _
            "05-29 Memorial Day;06-19 Juneteenth;07-04 Independence Day;" & _
            "09-04 Labor Day;10-09 Columbus Day;11-11 Veterans Day;" & _
            "11-23 Thanksgiving Day;12-25 Christmas Day", _
            ListText("USGS", 2023, False)
        TEST_Harness.AssertEqualText "USGS-2025-list", _
            "01-01 New Year's Day;01-20 Martin Luther King Jr. Day;" & _
            "02-17 Washington's Birthday;04-18 Good Friday;05-26 Memorial Day;" & _
            "06-19 Juneteenth;07-04 Independence Day;09-01 Labor Day;" & _
            "10-13 Columbus Day;11-11 Veterans Day;11-27 Thanksgiving Day;" & _
            "12-25 Christmas Day", _
            ListText("USGS", 2025, False)
        TEST_Harness.AssertEqualText "USGS-2026-list", _
            "01-01 New Year's Day;01-19 Martin Luther King Jr. Day;" & _
            "02-16 Washington's Birthday;05-25 Memorial Day;06-19 Juneteenth;" & _
            "07-03 Independence Day (observed);07-04 Independence Day;" & _
            "09-07 Labor Day;10-12 Columbus Day;11-11 Veterans Day;" & _
            "11-26 Thanksgiving Day;12-25 Christmas Day", _
            ListText("USGS", 2026, False)
        TEST_Harness.AssertEqualText "NYSE-2001-list", _
            "01-01 New Year's Day;01-15 Martin Luther King Jr. Day;" & _
            "02-19 Washington's Birthday;04-13 Good Friday;05-28 Memorial Day;" & _
            "07-04 Independence Day;09-03 Labor Day;09-11 Market closure;" & _
            "09-12 Market closure;09-13 Market closure;09-14 Market closure;" & _
            "11-22 Thanksgiving Day;12-25 Christmas Day", _
            ListText("NYSE", 2001, False)
        TEST_Harness.AssertEqualText "NYSE-2004-list", _
            "01-01 New Year's Day;01-19 Martin Luther King Jr. Day;" & _
            "02-16 Washington's Birthday;04-09 Good Friday;05-31 Memorial Day;" & _
            "06-11 National day of mourning;07-04 Independence Day;" & _
            "07-05 Independence Day (observed);09-06 Labor Day;" & _
            "11-25 Thanksgiving Day;12-24 Christmas Day (observed);" & _
            "12-25 Christmas Day", _
            ListText("NYSE", 2004, False)
        TEST_Harness.AssertEqualText "NYSE-2007-list", _
            "01-01 New Year's Day;01-02 National day of mourning;" & _
            "01-15 Martin Luther King Jr. Day;02-19 Washington's Birthday;" & _
            "04-06 Good Friday;05-28 Memorial Day;07-04 Independence Day;" & _
            "09-03 Labor Day;11-22 Thanksgiving Day;12-25 Christmas Day", _
            ListText("NYSE", 2007, False)
        TEST_Harness.AssertEqualText "NYSE-2012-list", _
            "01-01 New Year's Day;01-02 New Year's Day (observed);" & _
            "01-16 Martin Luther King Jr. Day;02-20 Washington's Birthday;" & _
            "04-06 Good Friday;05-28 Memorial Day;07-04 Independence Day;" & _
            "09-03 Labor Day;10-29 Hurricane Sandy;10-30 Hurricane Sandy;" & _
            "11-22 Thanksgiving Day;12-25 Christmas Day", _
            ListText("NYSE", 2012, False)
        TEST_Harness.AssertEqualText "NYSE-2018-list", _
            "01-01 New Year's Day;01-15 Martin Luther King Jr. Day;" & _
            "02-19 Washington's Birthday;03-30 Good Friday;05-28 Memorial Day;" & _
            "07-04 Independence Day;09-03 Labor Day;11-22 Thanksgiving Day;" & _
            "12-05 National day of mourning;12-25 Christmas Day", _
            ListText("NYSE", 2018, False)
        TEST_Harness.AssertEqualText "NYSE-2021-list", _
            "01-01 New Year's Day;01-18 Martin Luther King Jr. Day;" & _
            "02-15 Washington's Birthday;04-02 Good Friday;05-31 Memorial Day;" & _
            "07-04 Independence Day;07-05 Independence Day (observed);" & _
            "09-06 Labor Day;11-25 Thanksgiving Day;12-24 Christmas Day (observed);" & _
            "12-25 Christmas Day", _
            ListText("NYSE", 2021, False)
        TEST_Harness.AssertEqualText "NYSE-2022-list", _
            "01-01 New Year's Day;01-17 Martin Luther King Jr. Day;" & _
            "02-21 Washington's Birthday;04-15 Good Friday;05-30 Memorial Day;" & _
            "06-19 Juneteenth;06-20 Juneteenth (observed);07-04 Independence Day;" & _
            "09-05 Labor Day;11-24 Thanksgiving Day;12-25 Christmas Day;" & _
            "12-26 Christmas Day (observed)", _
            ListText("NYSE", 2022, False)
        TEST_Harness.AssertEqualText "NYSE-2025-list", _
            "01-01 New Year's Day;01-09 National day of mourning;" & _
            "01-20 Martin Luther King Jr. Day;02-17 Washington's Birthday;" & _
            "04-18 Good Friday;05-26 Memorial Day;06-19 Juneteenth;" & _
            "07-04 Independence Day;09-01 Labor Day;11-27 Thanksgiving Day;" & _
            "12-25 Christmas Day", _
            ListText("NYSE", 2025, False)
        TEST_Harness.AssertEqualText "NYSE-2027-list", _
            "01-01 New Year's Day;01-18 Martin Luther King Jr. Day;" & _
            "02-15 Washington's Birthday;03-26 Good Friday;05-31 Memorial Day;" & _
            "06-18 Juneteenth (observed);06-19 Juneteenth;07-04 Independence Day;" & _
            "07-05 Independence Day (observed);09-06 Labor Day;" & _
            "11-25 Thanksgiving Day;12-24 Christmas Day (observed);" & _
            "12-25 Christmas Day", _
            ListText("NYSE", 2027, False)
        TEST_Harness.AssertEqualText "GBLO-2002-list", _
            "01-01 New Year's Day;03-29 Good Friday;04-01 Easter Monday;" & _
            "05-06 Early May Bank Holiday;06-03 Golden Jubilee Bank Holiday;" & _
            "06-04 Spring Bank Holiday;08-26 Summer Bank Holiday;" & _
            "12-25 Christmas Day;12-26 Boxing Day", _
            ListText("GBLO", 2002, False)
        TEST_Harness.AssertEqualText "GBLO-2011-list", _
            "01-01 New Year's Day;01-03 New Year's Day (observed);" & _
            "04-22 Good Friday;04-25 Easter Monday;" & _
            "04-29 Royal Wedding Bank Holiday;05-02 Early May Bank Holiday;" & _
            "05-30 Spring Bank Holiday;08-29 Summer Bank Holiday;" & _
            "12-25 Christmas Day;12-26 Boxing Day;12-27 Christmas Day (observed)", _
            ListText("GBLO", 2011, False)
        TEST_Harness.AssertEqualText "GBLO-2012-list", _
            "01-01 New Year's Day;01-02 New Year's Day (observed);" & _
            "04-06 Good Friday;04-09 Easter Monday;05-07 Early May Bank Holiday;" & _
            "06-04 Spring Bank Holiday;06-05 Diamond Jubilee Bank Holiday;" & _
            "08-27 Summer Bank Holiday;12-25 Christmas Day;12-26 Boxing Day", _
            ListText("GBLO", 2012, False)
        TEST_Harness.AssertEqualText "GBLO-2016-list", _
            "01-01 New Year's Day;03-25 Good Friday;03-28 Easter Monday;" & _
            "05-02 Early May Bank Holiday;05-30 Spring Bank Holiday;" & _
            "08-29 Summer Bank Holiday;12-25 Christmas Day;12-26 Boxing Day;" & _
            "12-27 Christmas Day (observed)", _
            ListText("GBLO", 2016, False)
        TEST_Harness.AssertEqualText "GBLO-2020-list", _
            "01-01 New Year's Day;04-10 Good Friday;04-13 Easter Monday;" & _
            "05-08 Early May Bank Holiday (VE Day);05-25 Spring Bank Holiday;" & _
            "08-31 Summer Bank Holiday;12-25 Christmas Day;12-26 Boxing Day;" & _
            "12-28 Boxing Day (observed)", _
            ListText("GBLO", 2020, False)
        TEST_Harness.AssertEqualText "GBLO-2021-list", _
            "01-01 New Year's Day;04-02 Good Friday;04-05 Easter Monday;" & _
            "05-03 Early May Bank Holiday;05-31 Spring Bank Holiday;" & _
            "08-30 Summer Bank Holiday;12-25 Christmas Day;12-26 Boxing Day;" & _
            "12-27 Christmas Day (observed);12-28 Boxing Day (observed)", _
            ListText("GBLO", 2021, False)
        TEST_Harness.AssertEqualText "GBLO-2022-list", _
            "01-01 New Year's Day;01-03 New Year's Day (observed);" & _
            "04-15 Good Friday;04-18 Easter Monday;05-02 Early May Bank Holiday;" & _
            "06-02 Spring Bank Holiday;06-03 Platinum Jubilee Bank Holiday;" & _
            "08-29 Summer Bank Holiday;" & _
            "09-19 Bank Holiday for the State Funeral of Queen Elizabeth II;" & _
            "12-25 Christmas Day;12-26 Boxing Day;12-27 Christmas Day (observed)", _
            ListText("GBLO", 2022, False)
        TEST_Harness.AssertEqualText "GBLO-2023-list", _
            "01-01 New Year's Day;01-02 New Year's Day (observed);" & _
            "04-07 Good Friday;04-10 Easter Monday;05-01 Early May Bank Holiday;" & _
            "05-08 Bank Holiday for the Coronation of King Charles III;" & _
            "05-29 Spring Bank Holiday;08-28 Summer Bank Holiday;" & _
            "12-25 Christmas Day;12-26 Boxing Day", _
            ListText("GBLO", 2023, False)
        TEST_Harness.AssertEqualText "GBLO-2199-list", _
            "01-01 New Year's Day;04-12 Good Friday;04-15 Easter Monday;" & _
            "05-06 Early May Bank Holiday;05-27 Spring Bank Holiday;" & _
            "08-26 Summer Bank Holiday;12-25 Christmas Day;12-26 Boxing Day", _
            ListText("GBLO", 2199, False)
        TEST_Harness.AssertEqualText "NONE-2026-list", _
            "", _
            ListText("NONE", 2026, False)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseCoverage()

'
'------------------------------------------------------------------------------
'                              CHECK THE COVERAGE
'------------------------------------------------------------------------------
' PURPOSE
'   A built-in calendar covers 2000 to 2199, NONE every year; an unknown code
'   is reported before the year. 18 assertions.
'
' WHY THIS EXISTS
'   CALENDARS.md, Coverage: a date outside it is CALENDAR_COVERAGE, and NONE
'   covers the whole window
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Lists years at and beyond each edge, under each calendar and under codes
'   that are not in the table, then probes dates at the edges
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   YearOutcome, HolidayOutcome, TEST_Harness
'
' NOTES
'   TryClosedDays takes the code as the table writes it: an alias or a
'   lower-case code is resolved first by TryResolveCalendar
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseCoverage"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "coverage"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'The edges of the coverage
        TEST_Harness.AssertEqualText "EUTA-1999", "!CALENDAR_COVERAGE", YearOutcome("EUTA", 1999)
        TEST_Harness.AssertEqualText "EUTA-2000", "ok", YearOutcome("EUTA", 2000)
        TEST_Harness.AssertEqualText "EUTA-2199", "ok", YearOutcome("EUTA", 2199)
        TEST_Harness.AssertEqualText "EUTA-2200", "!CALENDAR_COVERAGE", YearOutcome("EUTA", 2200)
        TEST_Harness.AssertEqualText "USNY-1999", "!CALENDAR_COVERAGE", YearOutcome("USNY", 1999)
        TEST_Harness.AssertEqualText "USGS-2200", "!CALENDAR_COVERAGE", YearOutcome("USGS", 2200)
        TEST_Harness.AssertEqualText "NYSE-1999", "!CALENDAR_COVERAGE", YearOutcome("NYSE", 1999)
        TEST_Harness.AssertEqualText "GBLO-2200", "!CALENDAR_COVERAGE", YearOutcome("GBLO", 2200)
    'NONE covers the whole window
        TEST_Harness.AssertEqualText "NONE-1900", "ok", YearOutcome("NONE", 1900)
        TEST_Harness.AssertEqualText "NONE-9999", "ok", YearOutcome("NONE", 9999)
    'Codes not in the table, reported before the year
        TEST_Harness.AssertEqualText "alias", "!CALENDAR_UNKNOWN", YearOutcome("TARGET", 2026)
        TEST_Harness.AssertEqualText "lower-case", "!CALENDAR_UNKNOWN", YearOutcome("euta", 2026)
        TEST_Harness.AssertEqualText "empty", "!CALENDAR_UNKNOWN", YearOutcome(vbNullString, 2026)
        TEST_Harness.AssertEqualText "unknown-first", "!CALENDAR_UNKNOWN", YearOutcome("XXXX", 1999)
    'Dates at the edges
        TEST_Harness.AssertEqualText "GBLO-2199-12-31", OPEN_DAY, _
            HolidayOutcome("GBLO", VBA.DateSerial(2199, 12, 31))
        TEST_Harness.AssertEqualText "GBLO-1999-12-31", "!CALENDAR_COVERAGE", _
            HolidayOutcome("GBLO", VBA.DateSerial(1999, 12, 31))
        TEST_Harness.AssertEqualText "GBLO-2200-01-01", "!CALENDAR_COVERAGE", _
            HolidayOutcome("GBLO", VBA.DateSerial(2200, 1, 1))
        TEST_Harness.AssertEqualText "NONE-1900-03-01", OPEN_DAY, _
            HolidayOutcome("NONE", VBA.DateSerial(1900, 3, 1))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseHolidayOf()

'
'------------------------------------------------------------------------------
'                           CHECK ONE DATE AT A TIME
'------------------------------------------------------------------------------
' PURPOSE
'   The membership and the name of single dates, as KPR_Dates_IsHoliday and
'   KPR_Dates_HolidayName will ask them. 14 assertions.
'
' WHY THIS EXISTS
'   The acceptance criteria name these dates: no Good Friday and no Saturday
'   move in USNY, no 31 December when 1 January is a Saturday, the first
'   Juneteenth, and the Christmas substitutes of London
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Probes each date and compares its name, or open
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   HolidayOutcome, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseHolidayOf"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "holiday-of"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'London at Christmas 2022, 25 December on a Sunday
        TEST_Harness.AssertEqualText "GBLO-2022-12-26", "Boxing Day", _
            HolidayOutcome("GBLO", VBA.DateSerial(2022, 12, 26))
        TEST_Harness.AssertEqualText "GBLO-2022-12-27", "Christmas Day (observed)", _
            HolidayOutcome("GBLO", VBA.DateSerial(2022, 12, 27))
    'Independence Day 2026 on a Saturday: moved by the market, not by the Reserve Banks
        TEST_Harness.AssertEqualText "USNY-2026-07-03", OPEN_DAY, _
            HolidayOutcome("USNY", VBA.DateSerial(2026, 7, 3))
        TEST_Harness.AssertEqualText "USNY-2026-07-04", "Independence Day", _
            HolidayOutcome("USNY", VBA.DateSerial(2026, 7, 4))
        TEST_Harness.AssertEqualText "NYSE-2026-07-03", "Independence Day (observed)", _
            HolidayOutcome("NYSE", VBA.DateSerial(2026, 7, 3))
    'Good Friday 2026: an early close of the bond market, a close of the exchange
        TEST_Harness.AssertEqualText "USGS-2026-04-03", OPEN_DAY, _
            HolidayOutcome("USGS", VBA.DateSerial(2026, 4, 3))
        TEST_Harness.AssertEqualText "NYSE-2026-04-03", "Good Friday", _
            HolidayOutcome("NYSE", VBA.DateSerial(2026, 4, 3))
    'The euro changeover
        TEST_Harness.AssertEqualText "EUTA-2001-12-31", "Euro changeover closing day", _
            HolidayOutcome("EUTA", VBA.DateSerial(2001, 12, 31))
    'New Year's Day 2022 on a Saturday closes no 31 December
        TEST_Harness.AssertEqualText "USGS-2021-12-31", OPEN_DAY, _
            HolidayOutcome("USGS", VBA.DateSerial(2021, 12, 31))
        TEST_Harness.AssertEqualText "NYSE-2021-12-31", OPEN_DAY, _
            HolidayOutcome("NYSE", VBA.DateSerial(2021, 12, 31))
        TEST_Harness.AssertEqualText "USNY-2021-12-31", OPEN_DAY, _
            HolidayOutcome("USNY", VBA.DateSerial(2021, 12, 31))
    'The first Juneteenth of the Reserve Banks, and the Board-only closure before it
        TEST_Harness.AssertEqualText "USNY-2022-06-20", "Juneteenth (observed)", _
            HolidayOutcome("USNY", VBA.DateSerial(2022, 6, 20))
        TEST_Harness.AssertEqualText "USNY-2021-06-18", OPEN_DAY, _
            HolidayOutcome("USNY", VBA.DateSerial(2021, 6, 18))
    'The last covered year
        TEST_Harness.AssertEqualText "GBLO-2199-12-26", "Boxing Day", _
            HolidayOutcome("GBLO", VBA.DateSerial(2199, 12, 26))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseInvariants()

'
'------------------------------------------------------------------------------
'                  CHECK EVERY COVERED YEAR OF EACH CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Over the 200 covered years, each list is in its year, ascending, named and
'   free of the days the rules exclude. 10 assertions.
'
' WHY THIS EXISTS
'   The published lists cover a few years; these properties hold for every
'   year of the coverage
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each calendar, lists every covered year and records the first year that
'   breaks a property; a property holds when no year breaks it
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   FirstBadYear, TEST_Harness
'
' NOTES
'   - well-formed: every day in its year, strictly ascending, with a name
'   - no-good-friday: USNY never closes the Friday before Easter
'   - no-31-december: no United States calendar closes 31 December
'   - no-friday-observed: USNY never closes a Friday for a Saturday holiday
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseInvariants"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "invariants"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each list well formed, in every covered year
        TEST_Harness.AssertEqualText "EUTA-well-formed", "none", FirstBadYear("EUTA", "well-formed")
        TEST_Harness.AssertEqualText "USNY-well-formed", "none", FirstBadYear("USNY", "well-formed")
        TEST_Harness.AssertEqualText "USGS-well-formed", "none", FirstBadYear("USGS", "well-formed")
        TEST_Harness.AssertEqualText "NYSE-well-formed", "none", FirstBadYear("NYSE", "well-formed")
        TEST_Harness.AssertEqualText "GBLO-well-formed", "none", FirstBadYear("GBLO", "well-formed")
    'USNY: no Good Friday, and no Saturday holiday moved to a Friday
        TEST_Harness.AssertEqualText "USNY-no-good-friday", "none", _
            FirstBadYear("USNY", "no-good-friday")
        TEST_Harness.AssertEqualText "USNY-no-friday-observed", "none", _
            FirstBadYear("USNY", "no-friday-observed")
    'No United States calendar closes 31 December
        TEST_Harness.AssertEqualText "USNY-no-31-december", "none", _
            FirstBadYear("USNY", "no-31-december")
        TEST_Harness.AssertEqualText "USGS-no-31-december", "none", _
            FirstBadYear("USGS", "no-31-december")
        TEST_Harness.AssertEqualText "NYSE-no-31-december", "none", _
            FirstBadYear("NYSE", "no-31-december")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseRepeatable()

'
'------------------------------------------------------------------------------
'                      CHECK THAT RESULTS ARE INDEPENDENT
'------------------------------------------------------------------------------
' PURPOSE
'   A caller that changes the arrays it received changes no later result, and
'   the same question gives the same answer. 2 assertions.
'
' WHY THIS EXISTS
'   The calendars keep no state, and a caller never receives a structure that
'   another call reads
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Lists a year, changes the arrays received, lists it again; asks one date
'   twice
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   CORE_Calendars.TryClosedDays, ListText, HolidayOutcome, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.CaseRepeatable"

    Dim Before          As String           'The list before the change
    Dim Dates()         As Date             'Days received
    Dim DayNames()      As String           'Names received
    Dim Count           As Long             'Days received
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "repeatable"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Change every array received, then list the year again
        Before = ListText("GBLO", 2022, False)
        If CORE_Calendars.TryClosedDays("GBLO", 2022, Dates, DayNames, Count, Condition) Then
            Dates(1) = Dates(1) + 1
            DayNames(1) = "CHANGED"
        End If
        TEST_Harness.AssertEqualText "unchanged-by-caller", Before, ListText("GBLO", 2022, False)
    'One date asked twice
        TEST_Harness.AssertEqualText "same-answer", _
            HolidayOutcome("NYSE", VBA.DateSerial(2027, 12, 24)), _
            HolidayOutcome("NYSE", VBA.DateSerial(2027, 12, 24))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function ListText( _
    ByVal Code As String, _
    ByVal YearIn As Long, _
    ByVal WeekdaysOnly As Boolean) As String
'
'------------------------------------------------------------------------------
'                         WRITE A YEAR'S LIST AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the closed days of a year as one text.
'
' WHY THIS EXISTS
'   One text per year makes a failure show the whole difference
'
' INPUTS
'   Code
'     The calendar's code.
'
'   YearIn
'     The year.
'
'   WeekdaysOnly
'     True for the weekdays only, as month-day pairs separated by spaces;
'     False for every day with its name, separated by ";".
'
' RETURNS
'   String
'     The list, empty text for no day, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Lists the year with TryClosedDays, then writes each day.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_Calendars.TryClosedDays, CORE_Err.ConditionName, MonthDay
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.ListText"

    Dim Dates()         As Date             'Closed days
    Dim DayNames()      As String           'Their names
    Dim Count           As Long             'Days in the year
    Dim Condition       As KPRCondition     'Condition of the call
    Dim DayIndex        As Long             'Day being written
    Dim Text            As String           'The list so far

'------------------------------------------------------------------------------
' WRITE LIST
'------------------------------------------------------------------------------
    'A failure is its condition
        If Not CORE_Calendars.TryClosedDays(Code, YearIn, Dates, DayNames, Count, Condition) Then
            ListText = "!" & CORE_Err.ConditionName(Condition)
            Exit Function
        End If
    'Each day, in the list's order
        For DayIndex = 1 To Count
            If WeekdaysOnly Then
                If VBA.Weekday(Dates(DayIndex), vbMonday) < 6 Then
                    If VBA.Len(Text) > 0 Then Text = Text & " "
                    Text = Text & MonthDay(Dates(DayIndex))
                End If
            Else
                If VBA.Len(Text) > 0 Then Text = Text & ";"
                Text = Text & MonthDay(Dates(DayIndex)) & " " & DayNames(DayIndex)
            End If
        Next DayIndex
        ListText = Text

End Function

Private Function ResolveText(ByVal TextIn As String) As String

'
'------------------------------------------------------------------------------
'                          RESOLVE A CALENDAR AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Resolves a code or alias and writes the outcome as text.
'
' WHY THIS EXISTS
'   One text compares both the code and the condition
'
' INPUTS
'   TextIn
'     The code or alias.
'
' RETURNS
'   String
'     The code, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryResolveCalendar.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_Calendars.TryResolveCalendar, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.ResolveText"

    Dim Code            As String           'The resolved code
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The code, or the condition
        If CORE_Calendars.TryResolveCalendar(TextIn, Code, Condition) Then
            ResolveText = Code
        Else
            ResolveText = "!" & CORE_Err.ConditionName(Condition)
        End If

End Function

Private Function YearOutcome( _
    ByVal Code As String, _
    ByVal YearIn As Long) As String
'
'------------------------------------------------------------------------------
'                      LIST A YEAR AND REPORT THE OUTCOME
'------------------------------------------------------------------------------
' PURPOSE
'   Reports whether a year of a calendar can be listed.
'
' WHY THIS EXISTS
'   The coverage case asks only for the outcome
'
' INPUTS
'   Code
'     The code, as given.
'
'   YearIn
'     The year.
'
' RETURNS
'   String
'     ok, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryClosedDays.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_Calendars.TryClosedDays, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.YearOutcome"

    Dim Dates()         As Date             'Closed days
    Dim DayNames()      As String           'Their names
    Dim Count           As Long             'Days in the year
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'ok, or the condition
        If CORE_Calendars.TryClosedDays(Code, YearIn, Dates, DayNames, Count, Condition) Then
            YearOutcome = "ok"
        Else
            YearOutcome = "!" & CORE_Err.ConditionName(Condition)
        End If

End Function

Private Function HolidayOutcome( _
    ByVal Code As String, _
    ByVal DateIn As Date) As String
'
'------------------------------------------------------------------------------
'                         PROBE ONE DATE OF A CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Reports the holiday on a date, as text.
'
' WHY THIS EXISTS
'   One text compares membership, name and condition
'
' INPUTS
'   Code
'     The calendar's code.
'
'   DateIn
'     The date.
'
' RETURNS
'   String
'     The holiday's name, OPEN_DAY, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryHolidayOf.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_Calendars.TryHolidayOf, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.HolidayOutcome"

    Dim IsHoliday       As Boolean          'True when the date is closed
    Dim HolidayName     As String           'Its name
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The name, open, or the condition
        If Not CORE_Calendars.TryHolidayOf(Code, DateIn, IsHoliday, HolidayName, Condition) Then
            HolidayOutcome = "!" & CORE_Err.ConditionName(Condition)
        ElseIf IsHoliday Then
            HolidayOutcome = HolidayName
        Else
            HolidayOutcome = OPEN_DAY
        End If

End Function

Private Function FirstBadYear( _
    ByVal Code As String, _
    ByVal Rule As String) As String
'
'------------------------------------------------------------------------------
'                  FIND THE FIRST YEAR THAT BREAKS A PROPERTY
'------------------------------------------------------------------------------
' PURPOSE
'   Lists every covered year of a calendar and reports the first that breaks a
'   property.
'
' WHY THIS EXISTS
'   A property of all 200 years is one assertion, whose detail names the year
'
' INPUTS
'   Code
'     The calendar's code.
'
'   Rule
'     well-formed, no-good-friday, no-31-december or no-friday-observed.
'
' RETURNS
'   String
'     none, or the first year that breaks the property, or "!" and the
'     condition's identifier of a year that cannot be listed.
'
' BEHAVIOR
'   For each year from 2000 to 2199 lists the year, then tests each day.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_Calendars.TryClosedDays, CORE_Calendars.EasterSunday,
'   CORE_Err.ConditionName
'
' NOTES
'   An unknown property breaks in the first year, so a typing slip fails
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreCalendars.FirstBadYear"

    Dim Dates()         As Date             'Closed days
    Dim DayNames()      As String           'Their names
    Dim Count           As Long             'Days in the year
    Dim Condition       As KPRCondition     'Condition of the call
    Dim YearIn          As Long             'Year being listed
    Dim DayIndex        As Long             'Day being tested
    Dim Broken          As Boolean          'True when a day breaks the property

'------------------------------------------------------------------------------
' TEST YEARS
'------------------------------------------------------------------------------
    'The first year that breaks the property decides
        For YearIn = CORE_Calendars.COVERAGE_FIRST_YEAR To CORE_Calendars.COVERAGE_LAST_YEAR
            If Not CORE_Calendars.TryClosedDays(Code, YearIn, Dates, DayNames, Count, Condition) Then
                FirstBadYear = "!" & CORE_Err.ConditionName(Condition)
                Exit Function
            End If
            Broken = False
            For DayIndex = 1 To Count
                Select Case Rule
                    Case "well-formed"
                        If VBA.Year(Dates(DayIndex)) <> YearIn Then Broken = True
                        If VBA.Len(DayNames(DayIndex)) = 0 Then Broken = True
                        If DayIndex > 1 Then
                            If Dates(DayIndex) <= Dates(DayIndex - 1) Then Broken = True
                        End If
                    Case "no-good-friday"
                        If Dates(DayIndex) = CORE_Calendars.EasterSunday(YearIn) - 2 Then Broken = True
                    Case "no-31-december"
                        If (VBA.Month(Dates(DayIndex)) = 12) And (VBA.Day(Dates(DayIndex)) = 31) Then
                            Broken = True
                        End If
                    Case "no-friday-observed"
                        If (VBA.Weekday(Dates(DayIndex), vbMonday) = 5) And _
                            (VBA.InStr(1, DayNames(DayIndex), "(observed)", vbBinaryCompare) > 0) Then
                            Broken = True
                        End If
                    Case Else
                        Broken = True
                End Select
            Next DayIndex
            If Broken Then
                FirstBadYear = VBA.CStr(YearIn)
                Exit Function
            End If
        Next YearIn
        FirstBadYear = "none"

End Function

Private Function TableText(ByVal Table As Variant) As String

'
'------------------------------------------------------------------------------
'                           WRITE A TWO-COLUMN LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a two-column list as text: each row as first=second, rows separated
'   by ";".
'
' WHY THIS EXISTS
'   One text per list makes a failure show the whole difference
'
' INPUTS
'   Table
'     A two-dimensional array with two columns.
'
' RETURNS
'   String
'     The rows as text.
'
' BEHAVIOR
'   Joins the rows in order.
'
' ERROR POLICY
'   None: an error reaches the case's handler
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
    Const PROC_NAME     As String = "TEST_CoreCalendars.TableText"

    Dim RowIndex        As Long     'Row being written
    Dim Text            As String   'The rows so far

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Each row in order
        For RowIndex = LBound(Table, 1) To UBound(Table, 1)
            If VBA.Len(Text) > 0 Then Text = Text & ";"
            Text = Text & Table(RowIndex, 1) & "=" & Table(RowIndex, 2)
        Next RowIndex
        TableText = Text

End Function

Private Function MonthDay(ByVal DateIn As Date) As String

'
'------------------------------------------------------------------------------
'                        WRITE A DATE AS MONTH AND DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the month and the day of a date as MM-DD.
'
' WHY THIS EXISTS
'   The expected values are written so, independent of regional settings
'
' INPUTS
'   DateIn
'     The date.
'
' RETURNS
'   String
'     Two digits of the month, a hyphen and two digits of the day.
'
' BEHAVIOR
'   Pads each part with a leading zero.
'
' ERROR POLICY
'   None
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
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Zero-padded month and day
        MonthDay = VBA.Right$("0" & VBA.CStr(VBA.Month(DateIn)), 2) & "-" & _
            VBA.Right$("0" & VBA.CStr(VBA.Day(DateIn)), 2)

End Function
