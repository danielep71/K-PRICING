Attribute VB_Name = "TEST_BusinessDays"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: TEST_BusinessDays
'------------------------------------------------------------------------------
' PURPOSE
'   Tests of the KPR_DATES_BUSINESS_DAYS and KPR_DATES_CALENDAR_LISTS facades:
'   results of each of the ten functions, every condition of the Calendar,
'   Convention and Opt_Weekend arguments, the order of the call-level stages
'   and the array rules
'
' WHY THIS EXISTS
'   The facade joins the host rule, the shape engine, the convention, calendar
'   and weekend readers and the business-day core. These cases check the joined behaviour
'   through the supported entry points, as a worksheet calls them
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   RunBusinessDaysTests runs the suite. Option Private Module keeps it out of
'   the workbook's external surface. The cases call the worksheet functions
'   from VBA, so no worksheet host is identified and the 1900 serial contract
'   applies; they change no Excel state. Each result is encoded as text with
'   its type: B: a Boolean, D: an ISO date, L: a whole number, S: a text,
'   E: an Excel error number. CertifyBusinessDays certifies the normal run, as
'   .github/excel-evidence-policy.json lists it
'
' ERROR POLICY
'   As TEST_Harness.EndRun: a run that does not pass raises
'   TEST_Harness.ERR_TEST_FAILED, or the unexpected error that escaped the
'   runner. A refused start raises TEST_Harness.ERR_TEST_DIRTY_START
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, KPR_DATES_CALENDAR_LISTS, TEST_Harness
'
' NOTES
'   In a development workbook holding the modules of src/ and tests/modules/,
'   type TEST_BusinessDays.RunBusinessDaysTests in the Immediate window.
'   Expected results come from tests/derivations/business_day_reference.py,
'   day by day; error values from the data contract's Conditions table. A
'   worksheet caller and a 1904 workbook need a worksheet, and are left to the
'   Excel run
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'A complete run starts every case and evaluates every assertion once
    Private Const SUITE_NAME            As String = "business-days"     'Suite name in the run log
    Private Const EXPECTED_CASES        As Long = 14                    'Cases a complete run starts
    Private Const EXPECTED_ASSERTIONS   As Long = 209                   'Assertions a complete run evaluates

    'The native error numbers that the cases pass in
    Private Const ERROR_NA              As Long = 2042                  '#N/A
    Private Const ERROR_DIV0            As Long = 2007                  '#DIV/0!


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub RunBusinessDaysTests()

'
'------------------------------------------------------------------------------
'                           RUN BUSINESS DAYS TESTS
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case in a fixed order between BeginRun and EndRun. A passing
'   run ends with RESULT=PASS; suite=business-days; operation=PASS;
'   completeness=COMPLETE; cases=14; assertions=209; failures=0;
'   cleanup=PASS; recovery=NONE
'
' WHY THIS EXISTS
'   One entry point runs the suite and reports it through the harness, so
'   that a run is complete or visibly incomplete
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Starts the run, calls each case, then passes any error that escaped them
'   to EndRun
'
' ERROR POLICY
'   An error escaping a case handler is passed to EndRun, which reports it
'   and re-raises it unchanged. BeginRun's refusal propagates directly
'
' DEPENDENCIES
'   TEST_Harness.BeginRun, TEST_Harness.EndRun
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
    Const PROC_NAME     As String = "TEST_BusinessDays.RunBusinessDaysTests"

    Dim ErrNumber       As Long     'Runner error number; 0 for none
    Dim ErrSource       As String   'Runner error source
    Dim ErrDescription  As String   'Runner error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start the run; a refused start propagates directly
        TEST_Harness.BeginRun SUITE_NAME, "NORMAL", EXPECTED_CASES, _
            EXPECTED_ASSERTIONS
    'Send an error that escapes a case to the runner handler
        On Error GoTo RunFailed

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run every case in a fixed order
        CaseWeekend
        CaseHolidays
        CaseBusinessDays
        CaseShifts
        CaseBetween
        CaseRolls
        CaseConventionArgument
        CaseCalendarArgument
        CaseWeekendArgument
        CaseStages
        CaseArrays
        CaseCalendarLists
        CaseHolidayLists
        CaseHolidayNames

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

Public Sub CertifyBusinessDays( _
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
'   The certification entry point that .github/excel-evidence-policy.json
'   names.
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
'   Runs RunBusinessDaysTests, saves its log, certifies the run, then saves
'   the certification log.
'
' ERROR POLICY
'   TEST_Harness.EndCertification raises when the certification did not
'   pass.
'
' DEPENDENCIES
'   RunBusinessDaysTests, TEST_Harness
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
    Const PROC_NAME             As String = "TEST_BusinessDays.CertifyBusinessDays"

    Dim RunErrorNumber          As Long     'Error that ended the run; 0 for none
    Dim RunErrorDescription     As String   'Its description

'------------------------------------------------------------------------------
' CERTIFY
'------------------------------------------------------------------------------
    'Refuse state left by an earlier run and start the certification
        TEST_Harness.BeginCertification SUITE_NAME
    'Run the suite and capture the error that ended it
        On Error Resume Next
        RunBusinessDaysTests
        RunErrorNumber = Err.Number
        RunErrorDescription = Err.Description
    'Restore normal error handling
        On Error GoTo 0
    'Save the log and certify the run
        TEST_Harness.SaveLog Folder & "\business-days.log"
        TEST_Harness.CertifyRun "NORMAL", True, RunErrorNumber, _
            RunErrorDescription
    'Save the certification log, raising when the certification did not pass
        TEST_Harness.EndCertification Folder & _
            "\business-days-certification.log"

End Sub

'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Private Sub CaseWeekend()

'
'------------------------------------------------------------------------------
'                               TEST THE WEEKEND
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_IsWeekend under the default weekend, weekend numbers and weekend
'   strings. 9 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseWeekend"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "weekend"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each call and its expected result
        TEST_Harness.AssertEqualText "saturday-default", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-19"))
        TEST_Harness.AssertEqualText "friday-default", "B:FALSE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-18"))
        TEST_Harness.AssertEqualText "friday-code-7", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-18", 7))
        TEST_Harness.AssertEqualText "sunday-code-11", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-20", 11))
        TEST_Harness.AssertEqualText "saturday-code-11", "B:FALSE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-19", 11))
        TEST_Harness.AssertEqualText "saturday-string", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-19", "0000011"))
        TEST_Harness.AssertEqualText "monday-string", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-21", "1000000"))
        TEST_Harness.AssertEqualText "serial-input", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend(46375#))
        TEST_Harness.AssertEqualText "outside-every-coverage", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("1900-03-03"))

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

Private Sub CaseHolidays()

'
'------------------------------------------------------------------------------
'                           TEST HOLIDAY MEMBERSHIP
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_IsHoliday on built-in calendars, aliases, joint codes, a user
'   date and the coverage. 15 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseHolidays"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "holidays"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each call and its expected result
        TEST_Harness.AssertEqualText "euta-christmas", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-25", "EUTA"))
        TEST_Harness.AssertEqualText "euta-christmas-eve", "B:FALSE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", "EUTA"))
        TEST_Harness.AssertEqualText "euta-good-friday", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2027-03-26", "EUTA"))
        TEST_Harness.AssertEqualText "usny-juneteenth", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-06-19", "USNY"))
        TEST_Harness.AssertEqualText "usny-no-friday-observance", "B:FALSE", _
            Encoded(KPR_Dates_IsHoliday("2026-07-03", "USNY"))
        TEST_Harness.AssertEqualText "nyse-friday-observance", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-07-03", "NYSE"))
        TEST_Harness.AssertEqualText "holiday-on-saturday", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2027-12-25", "EUTA"))
        TEST_Harness.AssertEqualText "none-closes-nothing", "B:FALSE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-25", "NONE"))
        TEST_Harness.AssertEqualText "euta-alone", "B:FALSE", _
            Encoded(KPR_Dates_IsHoliday("2026-08-31", "EUTA"))
        TEST_Harness.AssertEqualText "joint-codes", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-08-31", "EUTA+GBLO"))
        TEST_Harness.AssertEqualText "alias-and-case", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-08-31", " target + london "))
        TEST_Harness.AssertEqualText "user-date", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-31", "2026-12-31"))
        TEST_Harness.AssertEqualText "coverage-before", "E:2042", _
            Encoded(KPR_Dates_IsHoliday("1999-12-31", "EUTA"))
        TEST_Harness.AssertEqualText "coverage-after", "E:2042", _
            Encoded(KPR_Dates_IsHoliday("2200-01-01", "USNY"))
        TEST_Harness.AssertEqualText "user-list-whole-window", "B:FALSE", _
            Encoded(KPR_Dates_IsHoliday("1900-03-01", "2026-12-31"))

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

Private Sub CaseBusinessDays()

'
'------------------------------------------------------------------------------
'                              TEST BUSINESS DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_IsBusinessDay on holidays, weekends, other weekends and the
'   coverage. 9 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseBusinessDays"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "business-days"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each call and its expected result
        TEST_Harness.AssertEqualText "open-eve", "B:TRUE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-24", "EUTA"))
        TEST_Harness.AssertEqualText "closed-holiday", "B:FALSE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-25", "EUTA"))
        TEST_Harness.AssertEqualText "closed-saturday", "B:FALSE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-26", "EUTA"))
        TEST_Harness.AssertEqualText "open-monday", "B:TRUE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-28", "EUTA"))
        TEST_Harness.AssertEqualText "friday-under-code-7", "B:FALSE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-18", "EUTA", 7))
        TEST_Harness.AssertEqualText "sunday-under-code-7", "B:TRUE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-20", "EUTA", 7))
        TEST_Harness.AssertEqualText "coverage-on-weekend", "E:2042", _
            Encoded(KPR_Dates_IsBusinessDay("1999-12-25", "EUTA"))
        TEST_Harness.AssertEqualText "month-end", "B:TRUE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-02-27", "GBLO"))
        TEST_Harness.AssertEqualText "year-end", "B:TRUE", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-31", "EUTA"))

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

Private Sub CaseShifts()

'
'------------------------------------------------------------------------------
'                           TEST BUSINESS-DAY SHIFTS
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_AddBusinessDays forwards, backwards, by zero, over month and
'   year ends, and to the edges. 14 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseShifts"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "shifts"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each call and its expected result
        TEST_Harness.AssertEqualText "over-christmas", "D:2026-12-28", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-24", 1, "EUTA"))
        TEST_Harness.AssertEqualText "over-new-year", "D:2027-01-04", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-31", 1, "EUTA"))
        TEST_Harness.AssertEqualText "back-over-new-year", "D:2026-12-31", _
            Encoded(KPR_Dates_AddBusinessDays("2027-01-04", -1, "EUTA"))
        TEST_Harness.AssertEqualText "zero-on-holiday", "D:2026-12-25", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-25", 0, "EUTA"))
        TEST_Harness.AssertEqualText "joint-calendar", "D:2027-01-04", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-31", 1, "EUTA+USNY"))
        TEST_Harness.AssertEqualText "over-easter", "D:2027-03-30", _
            Encoded(KPR_Dates_AddBusinessDays("2027-03-25", 1, "EUTA"))
        TEST_Harness.AssertEqualText "month-end", "D:2026-03-02", _
            Encoded(KPR_Dates_AddBusinessDays("2026-02-27", 1, "GBLO"))
        TEST_Harness.AssertEqualText "leap-day", "D:2028-02-29", _
            Encoded(KPR_Dates_AddBusinessDays("2028-02-28", 1, "NONE"))
        TEST_Harness.AssertEqualText "weekend-code-7", "D:2026-12-31", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-24", 5, "EUTA", 7))
        TEST_Harness.AssertEqualText "long-shift", "D:2027-01-04", _
            Encoded(KPR_Dates_AddBusinessDays("2026-01-02", 250, "USGS"))
        TEST_Harness.AssertEqualText "long-shift-back", "D:2025-12-31", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-31", -250, "USGS"))
        TEST_Harness.AssertEqualText "result-window", "E:2036", _
            Encoded(KPR_Dates_AddBusinessDays("9999-12-31", 1, "NONE"))
        TEST_Harness.AssertEqualText "walk-leaves-coverage", "E:2042", _
            Encoded(KPR_Dates_AddBusinessDays("2199-12-31", 1, "EUTA"))
        TEST_Harness.AssertEqualText "start-outside-coverage", "E:2042", _
            Encoded(KPR_Dates_AddBusinessDays("1999-12-31", 0, "EUTA"))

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

Private Sub CaseBetween()

'
'------------------------------------------------------------------------------
'                          TEST BUSINESS DAYS BETWEEN
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_BusinessDaysBetween in both directions, on equal dates and to
'   the coverage. 9 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseBetween"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "between"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each call and its expected result
        TEST_Harness.AssertEqualText "forward", "L:5", _
            Encoded(KPR_Dates_BusinessDaysBetween("2026-12-24", "2027-01-04", "EUTA"))
        TEST_Harness.AssertEqualText "backward", "L:-5", _
            Encoded(KPR_Dates_BusinessDaysBetween("2027-01-04", "2026-12-24", "EUTA"))
        TEST_Harness.AssertEqualText "equal", "L:0", _
            Encoded(KPR_Dates_BusinessDaysBetween("2026-12-24", "2026-12-24", "EUTA"))
        TEST_Harness.AssertEqualText "leap-day", "L:2", _
            Encoded(KPR_Dates_BusinessDaysBetween("2028-02-28", "2028-03-01", "NONE"))
        TEST_Harness.AssertEqualText "one-year", "L:258", _
            Encoded(KPR_Dates_BusinessDaysBetween("2026-12-31", "2027-12-31", "EUTA"))
        TEST_Harness.AssertEqualText "start-on-holiday", "L:1", _
            Encoded(KPR_Dates_BusinessDaysBetween("2026-12-25", "2026-12-28", "EUTA"))
        TEST_Harness.AssertEqualText "weekend-string", "L:26", _
            Encoded(KPR_Dates_BusinessDaysBetween("2026-12-01", "2026-12-31", "NONE", "0000001"))
        TEST_Harness.AssertEqualText "end-outside-coverage", "E:2042", _
            Encoded(KPR_Dates_BusinessDaysBetween("2199-12-31", "2200-01-02", "EUTA"))
        TEST_Harness.AssertEqualText "round-trip", "D:2027-01-04", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-24", _
                KPR_Dates_BusinessDaysBetween("2026-12-24", "2027-01-04", "EUTA"), "EUTA"))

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

Private Sub CaseRolls()

'
'------------------------------------------------------------------------------
'                          TEST THE ROLL CONVENTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_RollDate under each convention, at month ends, on a joint
'   calendar, a user list and the window's edges. 20 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contract CALC-15 and the Convention argument of the data contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
'
' NOTES
'   MODFOLLOWING at a month end and MODPRECEDING at a month start return
'   into the month, as CALC-15 steps 3, 5 and 8 say
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_BusinessDays.CaseRolls"

    Dim Holidays    As Variant 'A list of user holiday dates

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "rolls"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A closed date rolls by its convention; an open date and NONE keep it
        TEST_Harness.AssertEqualText "following-holiday", "D:2026-12-28", _
            Encoded(KPR_Dates_RollDate("2026-12-25", "FOLLOWING", "EUTA"))
        TEST_Harness.AssertEqualText "preceding-holiday", "D:2026-12-24", _
            Encoded(KPR_Dates_RollDate("2026-12-25", "PRECEDING", "EUTA"))
        TEST_Harness.AssertEqualText "business-day-unchanged", "D:2026-12-24", _
            Encoded(KPR_Dates_RollDate("2026-12-24", "FOLLOWING", "EUTA"))
        TEST_Harness.AssertEqualText "none-on-holiday", "D:2026-12-25", _
            Encoded(KPR_Dates_RollDate("2026-12-25", "NONE", "EUTA"))
        TEST_Harness.AssertEqualText "modfollowing-month-end", "D:2026-10-30", _
            Encoded(KPR_Dates_RollDate("2026-10-31", "MODFOLLOWING", "EUTA"))
        TEST_Harness.AssertEqualText "following-month-end", "D:2026-11-02", _
            Encoded(KPR_Dates_RollDate("2026-10-31", "FOLLOWING", "EUTA"))
        TEST_Harness.AssertEqualText "modpreceding-month-start", "D:2026-08-03", _
            Encoded(KPR_Dates_RollDate("2026-08-01", "MODPRECEDING", "EUTA"))
        TEST_Harness.AssertEqualText "preceding-month-start", "D:2026-07-31", _
            Encoded(KPR_Dates_RollDate("2026-08-01", "PRECEDING", "EUTA"))
        TEST_Harness.AssertEqualText "modfollowing-new-year", "D:2027-01-04", _
            Encoded(KPR_Dates_RollDate("2027-01-01", "MODFOLLOWING", "EUTA"))
        TEST_Harness.AssertEqualText "modpreceding-new-year", "D:2027-01-04", _
            Encoded(KPR_Dates_RollDate("2027-01-01", "MODPRECEDING", "EUTA"))
        TEST_Harness.AssertEqualText "joint-calendar", "D:2026-07-06", _
            Encoded(KPR_Dates_RollDate("2026-07-04", "MODFOLLOWING", "EUTA+USNY"))
        TEST_Harness.AssertEqualText "bank-holiday-month-end", "D:2026-08-28", _
            Encoded(KPR_Dates_RollDate("2026-08-31", "MODPRECEDING", "GBLO"))
        TEST_Harness.AssertEqualText "weekend-code-7", "D:2026-12-27", _
            Encoded(KPR_Dates_RollDate("2026-12-25", "FOLLOWING", "EUTA", 7))
    'At the window's edges the walk the month allows stays in, the other leaves it
        TEST_Harness.AssertEqualText "window-last-modfollowing", "D:9999-12-30", _
            Encoded(KPR_Dates_RollDate("9999-12-31", "MODFOLLOWING", "NONE", 16))
        TEST_Harness.AssertEqualText "window-last-following", "E:2036", _
            Encoded(KPR_Dates_RollDate("9999-12-31", "FOLLOWING", "NONE", 16))
        TEST_Harness.AssertEqualText "window-first-modpreceding", "D:1900-03-02", _
            Encoded(KPR_Dates_RollDate("1900-03-01", "MODPRECEDING", "NONE", 15))
        TEST_Harness.AssertEqualText "window-first-preceding", "E:2036", _
            Encoded(KPR_Dates_RollDate("1900-03-01", "PRECEDING", "NONE", 15))
        TEST_Harness.AssertEqualText "outside-coverage-none", "E:2042", _
            Encoded(KPR_Dates_RollDate("1999-12-31", "NONE", "EUTA"))
    'A user list rolls past its dates; MODFOLLOWING returns into the month
        Holidays = Column("2026-12-31", "2027-01-01")
        TEST_Harness.AssertEqualText "user-list-following", "D:2027-01-04", _
            Encoded(KPR_Dates_RollDate("2026-12-31", "FOLLOWING", Holidays))
        TEST_Harness.AssertEqualText "user-list-modfollowing", "D:2026-12-30", _
            Encoded(KPR_Dates_RollDate("2026-12-31", "MODFOLLOWING", Holidays))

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

Private Sub CaseConventionArgument()

'
'------------------------------------------------------------------------------
'                        CHECK THE CONVENTION ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   The tokens and aliases of Convention, each of its conditions, its stage
'   and an array of dates under one convention. 25 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contract CALC-15 and the Convention argument of the data contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseConventionArgument"

    Dim Item        As Collection 'An object that is not a Range
    Dim Result      As Variant    'The result of an array call

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "convention-argument"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Tokens and aliases, compared without letter case after the blanks around them
        TEST_Harness.AssertEqualText "alias-lower-case", "D:2026-12-28", _
            Encoded(KPR_Dates_RollDate("2026-12-26", "mf", "EUTA"))
        TEST_Harness.AssertEqualText "alias-blanks", "D:2026-12-28", _
            Encoded(KPR_Dates_RollDate("2026-12-26", " Modified Following ", "EUTA"))
        TEST_Harness.AssertEqualText "alias-tab", "D:2026-12-28", _
            Encoded(KPR_Dates_RollDate("2026-12-26", vbTab & "F", "EUTA"))
        TEST_Harness.AssertEqualText "alias-unadjusted", "D:2026-12-26", _
            Encoded(KPR_Dates_RollDate("2026-12-26", "U", "EUTA"))
        TEST_Harness.AssertEqualText "one-element-array", "D:2026-12-24", _
            Encoded(KPR_Dates_RollDate("2026-12-26", Array("P"), "EUTA"))
    'Each condition of the Convention argument is call-level
        Set Item = New Collection
        TEST_Harness.AssertEqualText "unknown", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", "MODF", "EUTA"))
        TEST_Harness.AssertEqualText "unknown-empty-text", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", "", "EUTA"))
        TEST_Harness.AssertEqualText "unknown-inner-blanks", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", "MODIFIED  FOLLOWING", "EUTA"))
        TEST_Harness.AssertEqualText "type-rejected-number", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", 1, "EUTA"))
        TEST_Harness.AssertEqualText "type-rejected-boolean", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", True, "EUTA"))
        TEST_Harness.AssertEqualText "type-rejected-date", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", DateSerial(2026, 12, 24), "EUTA"))
        TEST_Harness.AssertEqualText "type-rejected-null", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", Null, "EUTA"))
        TEST_Harness.AssertEqualText "setting-blank", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", Empty, "EUTA"))
        TEST_Harness.AssertEqualText "setting-blank-missing", "E:2015", _
            Encoded(ForwardRollDate("2026-12-26", "EUTA"))
        TEST_Harness.AssertEqualText "setting-not-scalar", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", Array("F", "P"), "EUTA"))
        TEST_Harness.AssertEqualText "shape-unsupported", "E:2015", _
            Encoded(KPR_Dates_RollDate("2026-12-26", Item, "EUTA"))
        TEST_Harness.AssertEqualText "error-propagated", "E:2042", _
            Encoded(KPR_Dates_RollDate("2026-12-26", CVErr(ERROR_NA), "EUTA"))
    'Convention is read at stage 3, after the shapes and before Calendar and the elements
        TEST_Harness.AssertEqualText "shape-before-convention", "E:2015", _
            Encoded(KPR_Dates_RollDate(Item, CVErr(ERROR_NA), "EUTA"))
        TEST_Harness.AssertEqualText "convention-before-calendar", "E:2042", _
            Encoded(KPR_Dates_RollDate("2026-12-25", CVErr(ERROR_NA), CVErr(ERROR_DIV0)))
        TEST_Harness.AssertEqualText "calendar-after-convention", "E:2007", _
            Encoded(KPR_Dates_RollDate("2026-12-25", "F", CVErr(ERROR_DIV0)))
        TEST_Harness.AssertEqualText "convention-before-elements", "E:2015", _
            Encoded(KPR_Dates_RollDate(CVErr(ERROR_DIV0), "MODF", "EUTA"))
        Set Item = Nothing
    'Each date of an array rolls on its own and keeps its error
        Result = KPR_Dates_RollDate(Column("2026-12-25", "bad", "2026-12-24"), "F", "EUTA")
        TEST_Harness.AssertEqualText "array-shape", "3x1", _
            ShapeText(Result)
        TEST_Harness.AssertEqualText "array-first", "D:2026-12-28", _
            Encoded(Result(1, 1))
        TEST_Harness.AssertEqualText "array-second", "E:2015", _
            Encoded(Result(2, 1))
        TEST_Harness.AssertEqualText "array-third", "D:2026-12-24", _
            Encoded(Result(3, 1))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the object reference
        Set Item = Nothing
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseCalendarArgument()

'
'------------------------------------------------------------------------------
'                         CHECK THE CALENDAR ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Each condition of the Calendar argument returns its call-level Excel
'   error. 16 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseCalendarArgument"

    Dim Item        As Collection 'An object that is not a Range
    Dim Large()     As Variant    'A list of 100,001 cells

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "calendar-argument"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A blank calendar is no calendar
        TEST_Harness.AssertEqualText "setting-blank-empty", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Empty))
        TEST_Harness.AssertEqualText "setting-blank-list", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Column(Empty, Empty)))
    'Text that names no calendar
        TEST_Harness.AssertEqualText "calendar-unknown-currency", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", "EUR"))
        TEST_Harness.AssertEqualText "calendar-unknown-empty-part", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", "EUTA+"))
        TEST_Harness.AssertEqualText "calendar-unknown-empty-text", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", ""))
        TEST_Harness.AssertEqualText "calendar-unknown-local-date", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", "31/12/2026"))
        TEST_Harness.AssertEqualText "calendar-unknown-in-list", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Column("EUTA", "XXXX")))
    'Values that are not a calendar
        TEST_Harness.AssertEqualText "calendar-type-rejected", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", True))
        TEST_Harness.AssertEqualText "calendar-type-rejected-null", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Null))
        TEST_Harness.AssertEqualText "calendar-list-window", "E:2036", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Column("EUTA", 60)))
        TEST_Harness.AssertEqualText "calendar-error-propagated", "E:2007", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Column("EUTA", CVErr(ERROR_DIV0))))
    'The second column holds descriptions of dates only
        TEST_Harness.AssertEqualText "list-shape-description-beside-code", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Pair("EUTA", "Target")))
        TEST_Harness.AssertEqualText "list-shape-description-not-text", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Pair("2026-12-31", 1)))
        TEST_Harness.AssertEqualText "list-shape-third-column", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Array("2026-12-31", "Eve", "x")))
    'A shape no argument takes, and a list beyond the capacity
        Set Item = New Collection
        TEST_Harness.AssertEqualText "shape-unsupported", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Item))
        Set Item = Nothing
        ReDim Large(1 To 100001, 1 To 1)
        TEST_Harness.AssertEqualText "capacity-exceeded", "E:2036", _
            Encoded(KPR_Dates_IsHoliday("2026-12-24", Large))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the object reference
        Set Item = Nothing
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseWeekendArgument()

'
'------------------------------------------------------------------------------
'                          CHECK THE WEEKEND ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Each condition of Opt_Weekend returns its call-level Excel error, and the
'   accepted forms read as the convention says. 14 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseWeekendArgument"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "weekend-argument"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each call and its expected result
        TEST_Harness.AssertEqualText "weekend-no-business-day", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", "1111111"))
        TEST_Harness.AssertEqualText "weekend-no-business-day-add", "E:2015", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-24", 1, "NONE", "1111111"))
        TEST_Harness.AssertEqualText "token-unknown-number", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", 8))
        TEST_Harness.AssertEqualText "token-unknown-zero", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", 0))
        TEST_Harness.AssertEqualText "token-unknown-fraction", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", 1.5))
        TEST_Harness.AssertEqualText "token-unknown-short-text", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", "000001"))
        TEST_Harness.AssertEqualText "token-unknown-number-text", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", "1"))
        TEST_Harness.AssertEqualText "type-rejected-boolean", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", True))
        TEST_Harness.AssertEqualText "not-scalar", "E:2015", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", Array(1, 2)))
        TEST_Harness.AssertEqualText "error-propagated", "E:2042", _
            Encoded(KPR_Dates_IsWeekend("2026-12-24", CVErr(ERROR_NA)))
        TEST_Harness.AssertEqualText "integer-tolerance", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-19", 1.0000000001))
        TEST_Harness.AssertEqualText "blank-is-default", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-19", Empty))
        TEST_Harness.AssertEqualText "one-element-array", "B:TRUE", _
            Encoded(KPR_Dates_IsWeekend("2026-12-18", Array(7)))
        TEST_Harness.AssertEqualText "missing-is-default", "B:FALSE", _
            Encoded(ForwardIsBusinessDay("2026-12-19", "NONE"))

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

Private Sub CaseStages()

'
'------------------------------------------------------------------------------
'                        CHECK THE ORDER OF THE STAGES
'------------------------------------------------------------------------------
' PURPOSE
'   Call-level failures come in the order of the stages, and element failures
'   stay at their position. 15 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseStages"

    Dim Item        As Collection 'An object that is not a Range
    Dim Large()     As Variant    'A row of 100,001 elements

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "stages"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A value argument's shape comes before the calendar
        Set Item = New Collection
        TEST_Harness.AssertEqualText "shape-before-calendar", "E:2015", _
            Encoded(KPR_Dates_IsHoliday(Item, CVErr(ERROR_DIV0)))
    'The calendar comes before the weekend, the shape match, the capacity and every element
        Set Item = Nothing
        ReDim Large(1 To 100001)
        TEST_Harness.AssertEqualText "calendar-before-weekend", "E:2007", _
            Encoded(KPR_Dates_IsBusinessDay("2026-12-24", CVErr(ERROR_DIV0), CVErr(ERROR_NA)))
        TEST_Harness.AssertEqualText "calendar-before-shape-match", "E:2007", _
            Encoded(KPR_Dates_AddBusinessDays(Array(46387, 46388), Array(1, 2, 3), _
                CVErr(ERROR_DIV0)))
        TEST_Harness.AssertEqualText "calendar-before-capacity", "E:2007", _
            Encoded(KPR_Dates_IsHoliday(Large, CVErr(ERROR_DIV0)))
        TEST_Harness.AssertEqualText "calendar-before-elements", "E:2015", _
            Encoded(KPR_Dates_IsHoliday(CVErr(ERROR_NA), "EUR"))
    'The weekend comes before the shape match
        TEST_Harness.AssertEqualText "weekend-before-shape-match", "E:2015", _
            Encoded(KPR_Dates_AddBusinessDays(Array(46387, 46388), Array(1, 2, 3), "EUTA", 8))
        TEST_Harness.AssertEqualText "shape-mismatch", "E:2015", _
            Encoded(KPR_Dates_AddBusinessDays(Array(46387, 46388), Array(1, 2, 3), "EUTA"))
    'Each element fails on its own, by the first failing argument
        TEST_Harness.AssertEqualText "date-text-format", "E:2015", _
            Encoded(KPR_Dates_IsHoliday("2026-1-5", "EUTA"))
        TEST_Harness.AssertEqualText "date-window", "E:2036", _
            Encoded(KPR_Dates_IsBusinessDay(60, "NONE"))
        TEST_Harness.AssertEqualText "input-error-propagated", "E:2042", _
            Encoded(KPR_Dates_IsHoliday(CVErr(ERROR_NA), "EUTA"))
        TEST_Harness.AssertEqualText "input-blank-required", "E:2015", _
            Encoded(KPR_Dates_IsHoliday(Empty, "EUTA"))
        TEST_Harness.AssertEqualText "integer-fraction", "E:2015", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-24", 2.5, "EUTA"))
        TEST_Harness.AssertEqualText "integer-range", "E:2036", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-24", 10000000000#, "EUTA"))
        TEST_Harness.AssertEqualText "first-failing-date", "E:2015", _
            Encoded(KPR_Dates_BusinessDaysBetween("bad", CVErr(ERROR_NA), "EUTA"))
        TEST_Harness.AssertEqualText "second-date", "E:2042", _
            Encoded(KPR_Dates_BusinessDaysBetween("2026-12-24", CVErr(ERROR_NA), "EUTA"))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the object reference
        Set Item = Nothing
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
CaseFailed:
    'Record the unexpected error against the case
        TEST_Harness.RecordCaseError Err.Number, Err.Source, Err.Description

End Sub

Private Sub CaseArrays()

'
'------------------------------------------------------------------------------
'                            CHECK ARRAYS AND LISTS
'------------------------------------------------------------------------------
' PURPOSE
'   The array rules of the value arguments, and the Calendar argument read as
'   one list. 18 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the business-day facade follows calculation
'   contracts CALC-11 to CALC-14 and the Calendar arguments of the data
'   contract
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_BUSINESS_DAYS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseArrays"

    Dim Result      As Variant 'Result of a call
    Dim Calendar    As Variant 'A list of codes and dates

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "arrays"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each position is evaluated on its own, by rows, and keeps its error
        Result = KPR_Dates_IsBusinessDay(Array("2026-12-24", "bad", "2026-12-25"), "EUTA")
        TEST_Harness.AssertEqualText "row-shape", "1x3", _
            ShapeText(Result)
        TEST_Harness.AssertEqualText "row-first", "B:TRUE", _
            Encoded(Result(1, 1))
        TEST_Harness.AssertEqualText "row-second", "E:2015", _
            Encoded(Result(1, 2))
        TEST_Harness.AssertEqualText "row-third", "B:FALSE", _
            Encoded(Result(1, 3))
    'A scalar shift repeats over a column of dates
        Result = KPR_Dates_AddBusinessDays(Column("2026-12-24", "2026-12-31"), 1, "EUTA")
        TEST_Harness.AssertEqualText "column-shape", "2x1", _
            ShapeText(Result)
        TEST_Harness.AssertEqualText "column-first", "D:2026-12-28", _
            Encoded(Result(1, 1))
        TEST_Harness.AssertEqualText "column-second", "D:2027-01-04", _
            Encoded(Result(2, 1))
    'Two date arrays of one shape pair element by element
        Result = KPR_Dates_BusinessDaysBetween(Array("2026-12-24", "2027-01-04"), _
            Array("2027-01-04", "2026-12-24"), "EUTA")
        TEST_Harness.AssertEqualText "pair", "L:-5|L:5", _
            Encoded(Result(1, 2)) & "|" & Encoded(Result(1, 1))
    'A one-element array is a scalar, and the calendar never shapes the result
        TEST_Harness.AssertEqualText "one-element-call", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday(Array("2026-12-25"), "EUTA"))
        TEST_Harness.AssertEqualText "calendar-list-not-shape", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-25", Column("EUTA", "GBLO")))
    'Codes on several rows join as codes joined with +
        TEST_Harness.AssertEqualText "rows-join", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-08-31", Column("EUTA", "GBLO")))
    'User dates with descriptions, beside codes, with blank rows skipped
        Calendar = Pairs("2026-12-31", "Year end", "EUTA", Empty, Empty, Empty, 46374#, Empty)
        TEST_Harness.AssertEqualText "list-user-date", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-31", Calendar))
        TEST_Harness.AssertEqualText "list-code", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-25", Calendar))
        TEST_Harness.AssertEqualText "list-serial", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-18", Calendar))
        TEST_Harness.AssertEqualText "list-open-day", "B:FALSE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-30", Calendar))
        TEST_Harness.AssertEqualText "list-shift", "D:2027-01-04", _
            Encoded(KPR_Dates_AddBusinessDays("2026-12-30", 1, Calendar))
    'A date given twice counts once
        TEST_Harness.AssertEqualText "duplicate-date", "L:4", _
            Encoded(KPR_Dates_BusinessDaysBetween("2026-12-28", "2027-01-04", _
                Column("2026-12-31", "2026-12-31", "NONE")))
    'A one-dimensional list is one row: a date and its description
        TEST_Harness.AssertEqualText "row-list", "B:TRUE", _
            Encoded(KPR_Dates_IsHoliday("2026-12-31", Array("2026-12-31", "Year end")))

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

Private Sub CaseCalendarLists()

'
'------------------------------------------------------------------------------
'                           CHECK THE CALENDAR LISTS
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_Calendars and KPR_Dates_CalendarAliases return the codes table
'   and its aliases, as two columns. 4 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the calendar facade follows calculation
'   contract CALC-16, steps 1 and 2
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_CALENDAR_LISTS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseCalendarLists"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "calendar-lists"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'The codes table, NONE last, as two columns
        TEST_Harness.AssertEqualText "calendars-shape", "6x2", _
            ShapeText(KPR_Dates_Calendars())
        TEST_Harness.AssertEqualText "calendars", _
            "S:EUTA=S:TARGET settlement days, euro area" & _
            "|S:USNY=S:New York banking days, on the Federal Reserve holiday schedule" & _
            "|S:USGS=S:U.S. Government Securities business days, on SIFMA's recommendations" & _
            "|S:NYSE=S:New York Stock Exchange business days" & _
            "|S:GBLO=S:London banking days, on the bank holidays of England and Wales" & _
            "|S:NONE=S:No holidays: only the weekend closes a day", _
            ListText(KPR_Dates_Calendars())
    'The aliases, in the order of the codes table
        TEST_Harness.AssertEqualText "aliases-shape", "7x2", _
            ShapeText(KPR_Dates_CalendarAliases())
        TEST_Harness.AssertEqualText "aliases", _
            "S:TARGET=S:EUTA|S:TARGET2=S:EUTA|S:T2=S:EUTA" & _
            "|S:FED=S:USNY|S:SIFMA=S:USGS|S:XNYS=S:NYSE|S:LONDON=S:GBLO", _
            ListText(KPR_Dates_CalendarAliases())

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

Private Sub CaseHolidayLists()

'
'------------------------------------------------------------------------------
'                           CHECK THE HOLIDAY LISTS
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_Holidays lists the holidays between two dates with their
'   names, refuses an empty or reversed range, an array at either end and a
'   list beyond the common cap, in the order of the call's stages.
'   25 assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the calendar facade follows calculation
'   contract CALC-16, steps 5 and 6, and its shapes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_CALENDAR_LISTS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseHolidayLists"

    Dim Large()     As Variant    'A list of 100,001 cells

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "holiday-lists"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A list beyond the capacity of Calendar
        ReDim Large(1 To 100001, 1 To 1)
    'A year of a built-in calendar, its weekend holiday included
        TEST_Harness.AssertEqualText "euta-2026-shape", "6x2", _
            ShapeText(KPR_Dates_Holidays("EUTA", "2026-01-01", "2026-12-31"))
        TEST_Harness.AssertEqualText "euta-2026", _
            "D:2026-01-01=S:New Year's Day|D:2026-04-03=S:Good Friday|" & _
            "D:2026-04-06=S:Easter Monday|D:2026-05-01=S:Labour Day|" & _
            "D:2026-12-25=S:Christmas Day|D:2026-12-26=S:Boxing Day", _
            ListText(KPR_Dates_Holidays("EUTA", "2026-01-01", "2026-12-31"))
        TEST_Harness.AssertEqualText "weekend-holiday", "D:2026-12-25=S:Christmas Day|D:2026-12-26=S:Boxing Day", _
            ListText(KPR_Dates_Holidays("EUTA", "2026-12-24", "2026-12-27"))
    'Joint calendars, aliases, user holidays, and dates given as dates
        TEST_Harness.AssertEqualText "joint-names", "D:2027-05-03=S:Early May Bank Holiday|D:2027-05-31=S:Memorial Day; Spring Bank Holiday", _
            ListText(KPR_Dates_Holidays("USNY+GBLO", "2027-05-01", "2027-05-31"))
        TEST_Harness.AssertEqualText "alias-one-day", "D:2026-12-25=S:Christmas Day", _
            ListText(KPR_Dates_Holidays("TARGET", "2026-12-25", "2026-12-25"))
        TEST_Harness.AssertEqualText "user-description", "D:2026-12-24=S:Office closed", _
            ListText(KPR_Dates_Holidays(Pair("2026-12-24", "Office closed"), "2026-01-01", "2026-12-31"))
        TEST_Harness.AssertEqualText "user-holiday", "D:2026-12-24=S:User holiday", _
            ListText(KPR_Dates_Holidays("2026-12-24", "2026-01-01", "2026-12-31"))
        TEST_Harness.AssertEqualText "dates-as-dates", "D:2026-12-25=S:Christmas Day|D:2026-12-26=S:Boxing Day", _
            ListText(KPR_Dates_Holidays("EUTA", VBA.DateSerial(2026, 12, 25), VBA.DateSerial(2026, 12, 26)))
        TEST_Harness.AssertEqualText "one-element-array", "D:2026-12-25=S:Christmas Day", _
            ListText(KPR_Dates_Holidays("EUTA", Column("2026-12-25"), Column("2026-12-25")))
    'An empty or reversed range cannot spill
        TEST_Harness.AssertEqualText "holidays-none-reversed", "E:2042", _
            Encoded(KPR_Dates_Holidays("EUTA", "2026-12-27", "2026-12-24"))
        TEST_Harness.AssertEqualText "holidays-none-empty", "E:2042", _
            Encoded(KPR_Dates_Holidays("EUTA", "2026-07-01", "2026-07-31"))
        TEST_Harness.AssertEqualText "holidays-none-calendar", "E:2042", _
            Encoded(KPR_Dates_Holidays("NONE", "2026-01-01", "2026-12-31"))
    'The coverage of a built-in calendar, at either end
        TEST_Harness.AssertEqualText "coverage-start", "E:2042", _
            Encoded(KPR_Dates_Holidays("EUTA", "1999-12-31", "2000-01-10"))
        TEST_Harness.AssertEqualText "coverage-end", "E:2042", _
            Encoded(KPR_Dates_Holidays("EUTA", "2199-12-20", "2200-01-01"))
    'One date at each end: an array is no list
        TEST_Harness.AssertEqualText "start-array", "E:2015", _
            Encoded(KPR_Dates_Holidays("EUTA", Column("2026-01-01", "2026-02-01"), "2026-12-31"))
        TEST_Harness.AssertEqualText "end-array", "E:2015", _
            Encoded(KPR_Dates_Holidays("EUTA", "2026-01-01", Column("2026-12-01", "2026-12-31")))
    'The shapes come first, then Calendar, then the dates
        TEST_Harness.AssertEqualText "stage-shape-before-calendar", "E:2015", _
            Encoded(KPR_Dates_Holidays(Large, Column("2026-01-01", "2026-02-01"), "2026-12-31"))
        TEST_Harness.AssertEqualText "stage-calendar-before-dates", "E:2036", _
            Encoded(KPR_Dates_Holidays(Column("EUTA", 60), "31/12/2026", "2026-12-31"))
        TEST_Harness.AssertEqualText "calendar-unknown", "E:2015", _
            Encoded(KPR_Dates_Holidays("EUR", "2026-01-01", "2026-12-31"))
    'The dates, in signature order
        TEST_Harness.AssertEqualText "start-text-format", "E:2015", _
            Encoded(KPR_Dates_Holidays("EUTA", "31/12/2026", "2026-12-31"))
        TEST_Harness.AssertEqualText "start-error-propagated", "E:2007", _
            Encoded(KPR_Dates_Holidays("EUTA", CVErr(ERROR_DIV0), CVErr(ERROR_NA)))
        TEST_Harness.AssertEqualText "end-error-propagated", "E:2042", _
            Encoded(KPR_Dates_Holidays("EUTA", "2026-01-01", CVErr(ERROR_NA)))
        TEST_Harness.AssertEqualText "start-blank", "E:2015", _
            Encoded(KPR_Dates_Holidays("EUTA", Empty, "2026-12-31"))
    'Two columns of 50,000 rows fit under the common cap, and of 50,001 do not
        TEST_Harness.AssertEqualText "capacity-fits", "50000x2", _
            ShapeText(KPR_Dates_Holidays(Consecutive(50000), "1900-03-01", "9999-12-31"))
        TEST_Harness.AssertEqualText "capacity-exceeded", "E:2036", _
            Encoded(KPR_Dates_Holidays(Consecutive(50001), "1900-03-01", "9999-12-31"))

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

Private Sub CaseHolidayNames()

'
'------------------------------------------------------------------------------
'                           CHECK THE HOLIDAY NAMES
'------------------------------------------------------------------------------
' PURPOSE
'   KPR_Dates_HolidayName names the holiday on a date, joins the names of
'   several calendars, and follows the array rules at DateIn. 16
'   assertions.
'
' WHY THIS EXISTS
'   Part of the evidence that the calendar facade follows calculation
'   contract CALC-16, steps 3 and 4
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the worksheet functions from VBA and compares each encoded result
'   with its expected text
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   KPR_DATES_CALENDAR_LISTS, TEST_Harness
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
    Const PROC_NAME As String = "TEST_BusinessDays.CaseHolidayNames"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "holiday-names"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A built-in holiday, a day no calendar closes, and a weekend holiday
        TEST_Harness.AssertEqualText "name", "S:Christmas Day", _
            Encoded(KPR_Dates_HolidayName("2026-12-25", "EUTA"))
        TEST_Harness.AssertEqualText "no-holiday", "S:", _
            Encoded(KPR_Dates_HolidayName("2026-12-24", "EUTA"))
        TEST_Harness.AssertEqualText "weekend-holiday", "S:Boxing Day", _
            Encoded(KPR_Dates_HolidayName("2026-12-26", "EUTA"))
        TEST_Harness.AssertEqualText "none-calendar", "S:", _
            Encoded(KPR_Dates_HolidayName("2026-12-25", "NONE"))
        TEST_Harness.AssertEqualText "date-as-date", "S:Christmas Day", _
            Encoded(KPR_Dates_HolidayName(VBA.DateSerial(2026, 12, 25), "EUTA"))
    'Different names joined in the order the calendars are given, one name once
        TEST_Harness.AssertEqualText "joint-names", "S:Memorial Day; Spring Bank Holiday", _
            Encoded(KPR_Dates_HolidayName("2027-05-31", "USNY+GBLO"))
        TEST_Harness.AssertEqualText "joint-names-reversed", "S:Spring Bank Holiday; Memorial Day", _
            Encoded(KPR_Dates_HolidayName("2027-05-31", "GBLO+USNY"))
        TEST_Harness.AssertEqualText "joint-one-name", "S:Washington's Birthday", _
            Encoded(KPR_Dates_HolidayName("2027-02-15", "USNY+USGS+NYSE"))
    'A user holiday's description, or User holiday
        TEST_Harness.AssertEqualText "user-description", "S:Office closed", _
            Encoded(KPR_Dates_HolidayName("2026-12-24", Pair("2026-12-24", "Office closed")))
        TEST_Harness.AssertEqualText "user-holiday", "S:User holiday", _
            Encoded(KPR_Dates_HolidayName("2026-12-24", "2026-12-24"))
    'The coverage and the dates fail at their own position
        TEST_Harness.AssertEqualText "coverage", "E:2042", _
            Encoded(KPR_Dates_HolidayName("1999-12-31", "EUTA"))
        TEST_Harness.AssertEqualText "error-propagated", "E:2007", _
            Encoded(KPR_Dates_HolidayName(CVErr(ERROR_DIV0), "EUTA"))
        TEST_Harness.AssertEqualText "array-shape", "3x1", _
            ShapeText(KPR_Dates_HolidayName(Column("2026-12-25", "1999-12-31", "x"), "EUTA"))
        TEST_Harness.AssertEqualText "array-elements", "S:Christmas Day|E:2042|E:2015", _
            ListText(KPR_Dates_HolidayName(Column("2026-12-25", "1999-12-31", "x"), "EUTA"))
    'A calendar that fails is one error for the whole call
        TEST_Harness.AssertEqualText "calendar-call-level", "E:2015", _
            Encoded(KPR_Dates_HolidayName(Column("2026-12-25", "2026-12-26"), "EUR"))
        TEST_Harness.AssertEqualText "calendar-call-level-shape", "scalar", _
            ShapeText(KPR_Dates_HolidayName(Column("2026-12-25", "2026-12-26"), "EUR"))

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

Private Function Encoded(ByVal Result As Variant) As String

'
'------------------------------------------------------------------------------
'                        ENCODE A RESULT WITH ITS TYPE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a scalar result as text that names its type and its value.
'
' WHY THIS EXISTS
'   One text compares the type and the value of a result at once, without
'   a conversion that depends on regional settings
'
' INPUTS
'   Result
'     A scalar result of a worksheet function.
'
' RETURNS
'   String
'     B:TRUE or B:FALSE for a Boolean, D:YYYY-MM-DD for a Date, L:n for a
'     Long, E:n for an Excel error with its number, and T: with the type
'     number for anything else.
'
' BEHAVIOR
'   Selects the form by VarType.
'
' ERROR POLICY
'   None.
'
' DEPENDENCIES
'   None
'
' NOTES
'   An array is T:8204, so a result that should be a scalar cannot pass.
'
' UPDATED
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ENCODE
'------------------------------------------------------------------------------
    'Select the form by type
        Select Case VarType(Result)
            Case vbBoolean
                If Result Then
                    Encoded = "B:TRUE"
                Else
                    Encoded = "B:FALSE"
                End If
            Case vbDate
                Encoded = "D:" & VBA.CStr(VBA.Year(Result)) & "-" & _
                    VBA.Right$("0" & VBA.CStr(VBA.Month(Result)), 2) & "-" & _
                    VBA.Right$("0" & VBA.CStr(VBA.Day(Result)), 2)
            Case vbLong
                Encoded = "L:" & VBA.CStr(Result)
            Case vbString
                Encoded = "S:" & Result
            Case vbError
                Encoded = "E:" & VBA.CStr(VBA.CLng(Result))
            Case Else
                Encoded = "T:" & VBA.CStr(VarType(Result))
        End Select

End Function

Private Function ShapeText(ByVal Result As Variant) As String

'
'------------------------------------------------------------------------------
'                          DESCRIBE A RESULT'S SHAPE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the rows and columns of a two-dimensional result as RxC.
'
' WHY THIS EXISTS
'   A non-scalar call returns a 1-based two-dimensional array of the
'   arguments' shape
'
' INPUTS
'   Result
'     The result of a worksheet function.
'
' RETURNS
'   String
'     RxC for a 1-based two-dimensional array; "scalar" for anything else.
'
' BEHAVIOR
'   Reads the bounds of both dimensions.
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
' DESCRIBE
'------------------------------------------------------------------------------
    'Only a 1-based array has rows and columns here
        ShapeText = "scalar"
        If Not IsArray(Result) Then Exit Function
        If LBound(Result, 1) <> 1 Or LBound(Result, 2) <> 1 Then Exit Function
        ShapeText = VBA.CStr(UBound(Result, 1)) & "x" & _
            VBA.CStr(UBound(Result, 2))

End Function

Private Function ListText(ByVal Result As Variant) As String

'
'------------------------------------------------------------------------------
'                            ENCODE A TABLE AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Encodes a two-dimensional result as text: each cell as Encoded writes it,
'   the cells of a row joined by =, the rows by |.
'
' WHY THIS EXISTS
'   A list compares as one text, so an assertion shows its whole content
'
' INPUTS
'   Result
'     A 1-based two-dimensional array, or a scalar.
'
' RETURNS
'   String
'     The rows as text; for a scalar, Encoded of it.
'
' BEHAVIOR
'   Visits the rows, then the columns of each row.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   Encoded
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
    Const PROC_NAME     As String = "TEST_BusinessDays.ListText"

    Dim Rows()          As String   'Each row as text
    Dim Fields()        As String   'Each cell of a row as text
    Dim RowIndex        As Long     'Row written
    Dim ColIndex        As Long     'Column written

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'A scalar is one cell
        If Not IsArray(Result) Then
            ListText = Encoded(Result)
            Exit Function
        End If
    'Each row, its cells joined
        ReDim Rows(1 To UBound(Result, 1))
        ReDim Fields(1 To UBound(Result, 2))
        For RowIndex = 1 To UBound(Result, 1)
            For ColIndex = 1 To UBound(Result, 2)
                Fields(ColIndex) = Encoded(Result(RowIndex, ColIndex))
            Next ColIndex
            Rows(RowIndex) = VBA.Join(Fields, "=")
        Next RowIndex
        ListText = VBA.Join(Rows, "|")

End Function

Private Function Consecutive(ByVal RowCount As Long) As Variant

'
'------------------------------------------------------------------------------
'                     BUILD A LIST OF CONSECUTIVE HOLIDAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a column of user holidays: the serials of consecutive days from
'   the first day of the window.
'
' WHY THIS EXISTS
'   A list of holidays reaches the common cap only with that many holidays
'   between its dates
'
' INPUTS
'   RowCount
'     The number of days.
'
' RETURNS
'   Variant
'     A two-dimensional array (1 To RowCount, 1 To 1) of serials from 61,
'     1900-03-01.
'
' BEHAVIOR
'   Writes one serial per row.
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
'   2026-12-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_BusinessDays.Consecutive"
    Const FIRST_SERIAL  As Long = 61

    Dim Days()          As Variant  'The column
    Dim RowIndex        As Long     'Row written

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'One day per row
        ReDim Days(1 To RowCount, 1 To 1)
        For RowIndex = 1 To RowCount
            Days(RowIndex, 1) = FIRST_SERIAL + RowIndex - 1
        Next RowIndex
        Consecutive = Days

End Function

Private Function Column(ParamArray Items() As Variant) As Variant

'
'------------------------------------------------------------------------------
'                           BUILD A ONE-COLUMN LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a 1-based array of one column, one item per row.
'
' WHY THIS EXISTS
'   A Calendar list or a column of dates is a column of a Range
'
' INPUTS
'   Items
'     The rows, in order.
'
' RETURNS
'   Variant
'     A Variant array (1 To n, 1 To 1).
'
' BEHAVIOR
'   Copies each item to its row.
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
    Const PROC_NAME     As String = "TEST_BusinessDays.Column"

    Dim Rows()          As Variant  'The column
    Dim RowIndex        As Long     'Row copied

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'One row per item
        ReDim Rows(1 To UBound(Items) - LBound(Items) + 1, 1 To 1)
        For RowIndex = 1 To UBound(Items) - LBound(Items) + 1
            Rows(RowIndex, 1) = Items(LBound(Items) + RowIndex - 1)
        Next RowIndex
        Column = Rows

End Function

Private Function Pair( _
    ByVal First As Variant, _
    ByVal Second As Variant) As Variant
'
'------------------------------------------------------------------------------
'                             BUILD A ONE-ROW LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a 1-based array of one row and two columns.
'
' WHY THIS EXISTS
'   A Calendar list's row holds a date and its description
'
' INPUTS
'   First
'     The first column.
'
'   Second
'     The second column.
'
' RETURNS
'   Variant
'     A Variant array (1 To 1, 1 To 2).
'
' BEHAVIOR
'   Copies both items.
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
    Const PROC_NAME     As String = "TEST_BusinessDays.Pair"

    Dim Cells(1 To 1, 1 To 2)   As Variant  'The row

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Both columns of one row
        Cells(1, 1) = First
        Cells(1, 2) = Second
        Pair = Cells

End Function

Private Function Pairs(ParamArray Items() As Variant) As Variant

'
'------------------------------------------------------------------------------
'                           BUILD A TWO-COLUMN LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a 1-based array of two columns from items given row by row.
'
' WHY THIS EXISTS
'   A Calendar list holds dates or codes and their descriptions
'
' INPUTS
'   Items
'     First column, second column, then the next row; an even number.
'
' RETURNS
'   Variant
'     A Variant array (1 To n / 2, 1 To 2).
'
' BEHAVIOR
'   Copies the items by rows.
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
    Const PROC_NAME     As String = "TEST_BusinessDays.Pairs"

    Dim Grid()          As Variant  'The list
    Dim RowIndex        As Long     'Row copied
    Dim RowCount        As Long     'Rows of the list

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Two items per row
        RowCount = (UBound(Items) - LBound(Items) + 1) \ 2
        ReDim Grid(1 To RowCount, 1 To 2)
        For RowIndex = 1 To RowCount
            Grid(RowIndex, 1) = Items(LBound(Items) + 2 * RowIndex - 2)
            Grid(RowIndex, 2) = Items(LBound(Items) + 2 * RowIndex - 1)
        Next RowIndex
        Pairs = Grid

End Function

Private Function ForwardIsBusinessDay( _
    ByVal DateIn As Variant, _
    ByVal Calendar As Variant, _
    Optional ByVal Weekend As Variant) As Variant
'
'------------------------------------------------------------------------------
'                          FORWARD AN OMITTED WEEKEND
'------------------------------------------------------------------------------
' PURPOSE
'   Calls KPR_Dates_IsBusinessDay with its own omitted Optional argument,
'   which arrives as Missing.
'
' WHY THIS EXISTS
'   A VBA caller that forwards an omitted Optional argument passes Missing,
'   which must select the default like an omitted control (data contract,
'   Control values)
'
' INPUTS
'   DateIn
'     The date
'
'   Calendar
'     The calendar
'
'   Weekend
'     Left out, so that it is Missing
'
' RETURNS
'   Variant
'     The result of KPR_Dates_IsBusinessDay
'
' BEHAVIOR
'   Forwards the three arguments
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   KPR_Dates_IsBusinessDay
'
' NOTES
'   None
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORWARD
'------------------------------------------------------------------------------
    'Weekend is Missing when the caller left it out
        ForwardIsBusinessDay = KPR_Dates_IsBusinessDay(DateIn, Calendar, _
            Weekend)

End Function

Private Function ForwardRollDate( _
    ByVal DateIn As Variant, _
    ByVal Calendar As Variant, _
    Optional ByVal Convention As Variant) As Variant
'
'------------------------------------------------------------------------------
'                        FORWARD AN OMITTED CONVENTION
'------------------------------------------------------------------------------
' PURPOSE
'   Calls KPR_Dates_RollDate with its own omitted Optional argument as the
'   convention, which arrives as Missing.
'
' WHY THIS EXISTS
'   A worksheet that leaves Convention out passes Missing, which must be
'   SETTING_BLANK and not an error passed in (data contract, Convention
'   argument)
'
' INPUTS
'   DateIn
'     The date
'
'   Calendar
'     The calendar
'
'   Convention
'     Left out, so that it is Missing
'
' RETURNS
'   Variant
'     The result of KPR_Dates_RollDate
'
' BEHAVIOR
'   Forwards the three arguments
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   KPR_Dates_RollDate
'
' NOTES
'   None
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORWARD
'------------------------------------------------------------------------------
    'Convention is Missing when the caller left it out
        ForwardRollDate = KPR_Dates_RollDate(DateIn, Convention, Calendar)

End Function
