Attribute VB_Name = "TEST_CoreBusinessDays"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: TEST_CoreBusinessDays
'------------------------------------------------------------------------------
' PURPOSE
'   Tests of CORE_BusinessDays and CJointCalendar: the weekend, calendar and
'   convention arguments, the holidays and business days of a joint
'   calendar, shifts, counts and rolls of business days, holiday names and
'   lists, and the sorted lists behind them
'
' WHY THIS EXISTS
'   A business-day function that is wrong by one day still returns a plausible
'   date. These cases compare the core with a reference that walks day by day,
'   on dates chosen at every holiday, weekend and limit of the contracts, and
'   on dates drawn at random
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   RunCoreBusinessDaysTests runs the suite. Option Private Module keeps it out
'   of the workbook's external surface. The cases change no Excel state.
'   CertifyCoreBusinessDays certifies its normal run, as
'   .github/excel-evidence-policy.json lists it
'
' ERROR POLICY
'   As TEST_Harness.EndRun: a run that does not pass raises
'   TEST_Harness.ERR_TEST_FAILED, or the unexpected error that escaped the
'   runner. A refused start raises TEST_Harness.ERR_TEST_DIRTY_START
'
' DEPENDENCIES
'   CORE_BusinessDays, CJointCalendar, CORE_Calendars, CORE_Err, TEST_Harness
'
' NOTES
'   - Sources of the expected values:
'     - tests/derivations/business_day_reference.py, written from
'       CALCULATION_CONTRACTS.md and DATA_CONTRACT.md; illustrative, a
'       cross-check that walks day by day
'     - the published examples of WORKDAY.INTL and NETWORKDAYS.INTL (SRC-52,
'       SRC-53), adjusted where CALC-14 leaves out the start date
'   - tests/test_business_day_reference.py keeps every literal of this module
'     equal to the reference
'   - In a development workbook, type
'     TEST_CoreBusinessDays.RunCoreBusinessDaysTests in the Immediate window
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'A complete run starts every case and evaluates every assertion once
    Private Const SUITE_NAME            As String = "core-business-days"    'Suite name in the run log
    Private Const EXPECTED_CASES        As Long = 16                        'Cases a complete run starts
    Private Const EXPECTED_ASSERTIONS   As Long = 470                       'Assertions a complete run evaluates


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub RunCoreBusinessDaysTests()

'
'------------------------------------------------------------------------------
'                         RUN CORE BUSINESS DAY TESTS
'------------------------------------------------------------------------------
' PURPOSE
'   Run every case in a fixed order between BeginRun and EndRun. A passing run
'   ends with RESULT=PASS; suite=core-business-days; operation=PASS;
'   completeness=COMPLETE; cases=16; assertions=470; failures=0; cleanup=PASS;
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
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.RunCoreBusinessDaysTests"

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
        CaseWeekend
        CaseReadCalendar
        CaseDescriptions
        CaseJointCalendar
        CaseHolidays
        CaseBusinessDays
        CaseAddBusinessDays
        CaseBetween
        CaseConvention
        CaseRollDate
        CaseHolidayNames
        CaseListHolidays
        CaseListMatchesCore
        CaseSamples
        CaseReuse
        CaseListHelpers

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

Public Sub CertifyCoreBusinessDays( _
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
'   Runs RunCoreBusinessDaysTests, saves its log, certifies the run, then saves
'   the certification log.
'
' ERROR POLICY
'   TEST_Harness.EndCertification raises when the certification did not pass.
'
' DEPENDENCIES
'   RunCoreBusinessDaysTests, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CertifyCoreBusinessDays"

    Dim RunErrorNumber          As Long     'Error that ended the run; 0 for none
    Dim RunErrorDescription     As String   'Its description

'------------------------------------------------------------------------------
' CERTIFY
'------------------------------------------------------------------------------
    'Refuse state left by an earlier run and start the certification
        TEST_Harness.BeginCertification SUITE_NAME
    'Run the suite and capture the error that ended it
        On Error Resume Next
        RunCoreBusinessDaysTests
        RunErrorNumber = Err.Number
        RunErrorDescription = Err.Description
    'Restore normal error handling
        On Error GoTo 0
    'Save the log and certify the run
        TEST_Harness.SaveLog Folder & "\core-business-days.log"
        TEST_Harness.CertifyRun "NORMAL", True, RunErrorNumber, RunErrorDescription
    'Save the certification log, raising when the certification did not pass
        TEST_Harness.EndCertification Folder & "\core-business-days-certification.log"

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
'                          READ THE WEEKEND ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Each weekend number and string of WORKDAY.INTL, and every control that is
'   refused. 44 assertions.
'
' WHY THIS EXISTS
'   DATA_CONTRACT.md, Weekend argument: Opt_Weekend follows WORKDAY.INTL and
'   NETWORKDAYS.INTL, and an invalid control is refused, never guessed
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads numbers, strings and other types, and writes the closed weekdays
'   Monday first
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   WeekendText, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseWeekend"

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
    'Blank is the default, Saturday and Sunday
        TEST_Harness.AssertEqualText "empty", "0000011", WeekendText(Empty)
    'The numbers of two closed days, 1 to 7
        TEST_Harness.AssertEqualText "number-1", "0000011", WeekendText(1)
        TEST_Harness.AssertEqualText "number-2", "1000001", WeekendText(2)
        TEST_Harness.AssertEqualText "number-3", "1100000", WeekendText(3)
        TEST_Harness.AssertEqualText "number-4", "0110000", WeekendText(4)
        TEST_Harness.AssertEqualText "number-5", "0011000", WeekendText(5)
        TEST_Harness.AssertEqualText "number-6", "0001100", WeekendText(6)
        TEST_Harness.AssertEqualText "number-7", "0000110", WeekendText(7)
    'The numbers of one closed day, 11 to 17
        TEST_Harness.AssertEqualText "number-11", "0000001", WeekendText(11)
        TEST_Harness.AssertEqualText "number-12", "1000000", WeekendText(12)
        TEST_Harness.AssertEqualText "number-13", "0100000", WeekendText(13)
        TEST_Harness.AssertEqualText "number-14", "0010000", WeekendText(14)
        TEST_Harness.AssertEqualText "number-15", "0001000", WeekendText(15)
        TEST_Harness.AssertEqualText "number-16", "0000100", WeekendText(16)
        TEST_Harness.AssertEqualText "number-17", "0000010", WeekendText(17)
    'Numbers read by the integer rules
        TEST_Harness.AssertEqualText "tolerance", "0000011", WeekendText(1.0000000001)
        TEST_Harness.AssertEqualText "currency", "1000001", WeekendText(VBA.CCur(2))
        TEST_Harness.AssertEqualText "decimal", "0000010", WeekendText(VBA.CDec(17))
    'Numbers that name no weekend
        TEST_Harness.AssertEqualText "number-zero", "!CONTROL_TOKEN_UNKNOWN", WeekendText(0)
        TEST_Harness.AssertEqualText "number-eight", "!CONTROL_TOKEN_UNKNOWN", WeekendText(8)
        TEST_Harness.AssertEqualText "number-ten", "!CONTROL_TOKEN_UNKNOWN", WeekendText(10)
        TEST_Harness.AssertEqualText "number-eighteen", "!CONTROL_TOKEN_UNKNOWN", WeekendText(18)
        TEST_Harness.AssertEqualText "number-negative", "!CONTROL_TOKEN_UNKNOWN", WeekendText(-1)
        TEST_Harness.AssertEqualText "number-fraction", "!CONTROL_TOKEN_UNKNOWN", WeekendText(1.5)
        TEST_Harness.AssertEqualText "number-range", "!CONTROL_TOKEN_UNKNOWN", _
            WeekendText(3000000000#)
    'Strings of seven characters 0 or 1, Monday first
        TEST_Harness.AssertEqualText "string-0000011", "0000011", WeekendText("0000011")
        TEST_Harness.AssertEqualText "string-1000001", "1000001", WeekendText("1000001")
        TEST_Harness.AssertEqualText "string-0010001", "0010001", WeekendText("0010001")
        TEST_Harness.AssertEqualText "string-1111110", "1111110", WeekendText("1111110")
        TEST_Harness.AssertEqualText "string-0000000", "0000000", WeekendText("0000000")
        TEST_Harness.AssertEqualText "string-0111111", "0111111", WeekendText("0111111")
    'A string that closes every day
        TEST_Harness.AssertEqualText "string-1111111", "!WEEKEND_NO_BUSINESS_DAY", _
            WeekendText("1111111")
    'Strings that name no weekend
        TEST_Harness.AssertEqualText "string-short", "!CONTROL_TOKEN_UNKNOWN", WeekendText("000001")
        TEST_Harness.AssertEqualText "string-long", "!CONTROL_TOKEN_UNKNOWN", _
            WeekendText("00000111")
        TEST_Harness.AssertEqualText "string-letter", "!CONTROL_TOKEN_UNKNOWN", _
            WeekendText("00000a1")
        TEST_Harness.AssertEqualText "string-digit", "!CONTROL_TOKEN_UNKNOWN", _
            WeekendText("0000021")
        TEST_Harness.AssertEqualText "string-one", "!CONTROL_TOKEN_UNKNOWN", WeekendText("1")
        TEST_Harness.AssertEqualText "string-blank", "!CONTROL_TOKEN_UNKNOWN", WeekendText("")
        TEST_Harness.AssertEqualText "string-leading-space", "!CONTROL_TOKEN_UNKNOWN", _
            WeekendText(" 000011")
        TEST_Harness.AssertEqualText "string-trailing-space", "!CONTROL_TOKEN_UNKNOWN", _
            WeekendText("000011 ")
    'Types that are no weekend
        TEST_Harness.AssertEqualText "type-boolean", "!CONTROL_TYPE_REJECTED", WeekendText(True)
        TEST_Harness.AssertEqualText "type-null", "!CONTROL_TYPE_REJECTED", WeekendText(Null)
        TEST_Harness.AssertEqualText "type-date", "!CONTROL_TYPE_REJECTED", _
            WeekendText(VBA.DateSerial(2026, 12, 17))
        TEST_Harness.AssertEqualText "type-error", "!CONTROL_TYPE_REJECTED", _
            WeekendText(VBA.CVErr(2042))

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

Private Sub CaseReadCalendar()

'
'------------------------------------------------------------------------------
'                          READ THE CALENDAR ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Every kind of value of the Calendar argument, its shape and its blank
'   forms. 45 assertions.
'
' WHY THIS EXISTS
'   DATA_CONTRACT.md, Calendar argument: every element that is not blank is
'   read, and one that cannot be read rejects the call, because a calendar with
'   one holiday missing still returns plausible dates
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads scalars, columns and tables, and writes ok or the condition
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   ReadOutcome, PassedText, ColumnOf, TableOf, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseReadCalendar"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "read-calendar"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Codes, aliases and joined codes
        TEST_Harness.AssertEqualText "code", "ok", ReadOutcome("EUTA")
        TEST_Harness.AssertEqualText "alias", "ok", ReadOutcome("target")
        TEST_Harness.AssertEqualText "joined", "ok", ReadOutcome(" EUTA + usny ")
        TEST_Harness.AssertEqualText "none", "ok", ReadOutcome("NONE")
        TEST_Harness.AssertEqualText "none-joined", "ok", ReadOutcome("NONE+GBLO")
    'Text that names no calendar
        TEST_Harness.AssertEqualText "text-empty-part-end", "!CALENDAR_UNKNOWN", _
            ReadOutcome("EUTA+")
        TEST_Harness.AssertEqualText "text-empty-part-middle", "!CALENDAR_UNKNOWN", _
            ReadOutcome("EUTA++USNY")
        TEST_Harness.AssertEqualText "text-empty-text", "!CALENDAR_UNKNOWN", ReadOutcome("")
        TEST_Harness.AssertEqualText "text-currency", "!CALENDAR_UNKNOWN", ReadOutcome("EUR")
        TEST_Harness.AssertEqualText "text-locale-date", "!CALENDAR_UNKNOWN", _
            ReadOutcome("31/12/2026")
        TEST_Harness.AssertEqualText "text-number-text", "!CALENDAR_UNKNOWN", ReadOutcome("46016")
        TEST_Harness.AssertEqualText "text-impossible-date", "!CALENDAR_UNKNOWN", _
            ReadOutcome("2026-02-30")
        TEST_Harness.AssertEqualText "text-unknown", "!CALENDAR_UNKNOWN", ReadOutcome("XXXX")
    'User holidays: exact ISO text, numbers and dates
        TEST_Harness.AssertEqualText "iso", "ok", ReadOutcome("2026-12-28")
        TEST_Harness.AssertEqualText "serial", "ok", ReadOutcome(46019)
        TEST_Harness.AssertEqualText "serial-time", "ok", ReadOutcome(46019.75)
        TEST_Harness.AssertEqualText "date", "ok", ReadOutcome(VBA.DateSerial(2026, 12, 28))
        TEST_Harness.AssertEqualText "window-first", "ok", ReadOutcome("1900-03-01")
        TEST_Harness.AssertEqualText "window-last", "ok", ReadOutcome("9999-12-31")
    'Dates outside the window
        TEST_Harness.AssertEqualText "window-iso-before", "!CALENDAR_LIST_WINDOW", _
            ReadOutcome("1900-02-28")
        TEST_Harness.AssertEqualText "window-iso-after", "!CALENDAR_LIST_WINDOW", _
            ReadOutcome("0050-01-01")
        TEST_Harness.AssertEqualText "window-serial-before", "!CALENDAR_LIST_WINDOW", _
            ReadOutcome(60)
        TEST_Harness.AssertEqualText "window-serial-after", "!CALENDAR_LIST_WINDOW", _
            ReadOutcome(2958466)
        TEST_Harness.AssertEqualText "window-negative", "!CALENDAR_LIST_WINDOW", ReadOutcome(-1)
    'Types that are no calendar
        TEST_Harness.AssertEqualText "type-boolean", "!CALENDAR_TYPE_REJECTED", ReadOutcome(True)
        TEST_Harness.AssertEqualText "type-null", "!CALENDAR_TYPE_REJECTED", ReadOutcome(Null)
    'An Excel error is passed on unchanged
        TEST_Harness.AssertEqualText "error", "!CALENDAR_ERROR_PROPAGATED", _
            ReadOutcome(VBA.CVErr(2042))
        TEST_Harness.AssertEqualText "error-passed", "Error 2042", PassedText(VBA.CVErr(2042))
        TEST_Harness.AssertEqualText "error-in-column", "Error 2007", _
            PassedText(ColumnOf("EUTA", VBA.CVErr(2007), "XXXX"))
    'Blank calendars
        TEST_Harness.AssertEqualText "blank", "!SETTING_BLANK", ReadOutcome(Empty)
        TEST_Harness.AssertEqualText "blank-column", "!SETTING_BLANK", _
            ReadOutcome(ColumnOf(Empty, Empty))
        TEST_Harness.AssertEqualText "blank-table", "!SETTING_BLANK", _
            ReadOutcome(TableOf(2, Empty, Empty, Empty, Empty))
    'Columns: blank rows are skipped, the first row that fails decides
        TEST_Harness.AssertEqualText "column", "ok", _
            ReadOutcome(ColumnOf("EUTA", Empty, "2026-12-28", 46020))
        TEST_Harness.AssertEqualText "column-first-type", "!CALENDAR_TYPE_REJECTED", _
            ReadOutcome(ColumnOf("EUTA", True, "XXXX"))
        TEST_Harness.AssertEqualText "column-first-code", "!CALENDAR_UNKNOWN", _
            ReadOutcome(ColumnOf("XXXX", True))
        TEST_Harness.AssertEqualText "column-window", "!CALENDAR_LIST_WINDOW", _
            ReadOutcome(ColumnOf("EUTA", 10))
        TEST_Harness.AssertEqualText "row", "ok", ReadOutcome(TableOf(2, "EUTA", Empty))
    'Descriptions in a second column
        TEST_Harness.AssertEqualText "label", "ok", _
            ReadOutcome(TableOf(2, "2026-12-28", "Staff day", "2026-12-29", Empty))
        TEST_Harness.AssertEqualText "label-beside-code", "!CALENDAR_LIST_SHAPE", _
            ReadOutcome(TableOf(2, "EUTA", "Target"))
        TEST_Harness.AssertEqualText "label-beside-blank", "!CALENDAR_LIST_SHAPE", _
            ReadOutcome(TableOf(2, Empty, "Staff day"))
        TEST_Harness.AssertEqualText "label-number", "!CALENDAR_LIST_SHAPE", _
            ReadOutcome(TableOf(2, "2026-12-28", 5))
        TEST_Harness.AssertEqualText "label-error", "!CALENDAR_LIST_SHAPE", _
            ReadOutcome(TableOf(2, "2026-12-28", VBA.CVErr(2042)))
        TEST_Harness.AssertEqualText "label-boolean", "!CALENDAR_LIST_SHAPE", _
            ReadOutcome(TableOf(2, "2026-12-28", False))
    'A third column is refused before any cell is read
        TEST_Harness.AssertEqualText "third-column", "!CALENDAR_LIST_SHAPE", _
            ReadOutcome(TableOf(3, "EUTA", Empty, Empty))
        TEST_Harness.AssertEqualText "third-column-error", "!CALENDAR_LIST_SHAPE", _
            ReadOutcome(TableOf(3, VBA.CVErr(2042), Empty, Empty))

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

Private Sub CaseDescriptions()

'
'------------------------------------------------------------------------------
'                    KEEP THE DESCRIPTIONS OF USER HOLIDAYS
'------------------------------------------------------------------------------
' PURPOSE
'   A user holiday keeps the description of its first row; a date given twice
'   counts once. 7 assertions.
'
' WHY THIS EXISTS
'   DATA_CONTRACT.md, Calendar argument, Descriptions and Duplicates; CALC-16
'   lists the description as the holiday's name
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads tables of dates and descriptions out of order and with repeats, then
'   looks the dates up
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   LabelText, TableOf, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseDescriptions"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "descriptions"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Rows out of order keep their descriptions
        TEST_Harness.AssertEqualText "first", "First", _
            LabelText(TableOf(2, "2026-12-29", "Second", "2026-12-28", "First", "2026-12-29", "Repeat", 46022, Empty), "2026-12-28")
        TEST_Harness.AssertEqualText "repeat-keeps-first", "Second", _
            LabelText(TableOf(2, "2026-12-29", "Second", "2026-12-28", "First", "2026-12-29", "Repeat", 46022, Empty), "2026-12-29")
        TEST_Harness.AssertEqualText "no-description", "", _
            LabelText(TableOf(2, "2026-12-29", "Second", "2026-12-28", "First", "2026-12-29", "Repeat", 46022, Empty), "2026-12-31")
        TEST_Harness.AssertEqualText "not-listed", "", _
            LabelText(TableOf(2, "2026-12-29", "Second", "2026-12-28", "First", "2026-12-29", "Repeat", 46022, Empty), "2026-12-30")
    'A built-in holiday has no user description
        TEST_Harness.AssertEqualText "built-in", "", _
            LabelText(TableOf(2, "EUTA", Empty), "2026-12-25")
    'A date given twice counts once
        TEST_Harness.AssertEqualText "count-once", "4", _
            BetweenText("2026-12-28|2026-12-28", "2026-12-24", "2026-12-31", 1)
        TEST_Harness.AssertEqualText "code-once", "19", _
            BetweenText("EUTA|EUTA+TARGET", "2026-12-17", "2027-01-15", 1)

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

Private Sub CaseJointCalendar()

'
'------------------------------------------------------------------------------
'                         DESCRIBE THE JOINT CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   The coverage, the open weekdays and the weekend of a joint calendar. 21
'   assertions.
'
' WHY THIS EXISTS
'   CALENDARS.md, Coverage: a built-in calendar covers 2000 to 2199, and a
'   calendar of user holidays alone covers the whole window
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds calendars and reads their coverage, their open weekdays and their
'   weekend days
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   BuildCalendar, IsoOf, DateOf, CJointCalendar, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseJointCalendar"

    Dim Calendar        As CJointCalendar   'The calendar described
    Dim Outcome         As String           'Outcome of reading it

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "joint-calendar"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'The coverage of a built-in calendar
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar("NONE+EUTA", 1, Calendar)
        TEST_Harness.AssertEqualText "built-in-read", "", Outcome
        TEST_Harness.AssertEqualText "built-in-first", "2000-01-01", IsoOf(Calendar.FirstDay())
        TEST_Harness.AssertEqualText "built-in-last", "2199-12-31", IsoOf(Calendar.LastDay())
        TEST_Harness.AssertTrue "built-in-has", Calendar.HasBuiltIn(), "built in has"
    'NONE and user holidays cover the window
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar("NONE|2026-12-28", "0000000", Calendar)
        TEST_Harness.AssertEqualText "window-read", "", Outcome
        TEST_Harness.AssertEqualText "window-first", "1900-03-01", IsoOf(Calendar.FirstDay())
        TEST_Harness.AssertEqualText "window-last", "9999-12-31", IsoOf(Calendar.LastDay())
        TEST_Harness.AssertTrue "window-has", Not Calendar.HasBuiltIn(), "not window has"
        TEST_Harness.AssertEqualDouble "window-open", 7, Calendar.OpenPerWeek()
        TEST_Harness.AssertTrue "window-no-weekend", Not Calendar.IsWeekend(DateOf("2026-12-27")), _
            "not window no weekend"
        TEST_Harness.AssertTrue "covered-early", Calendar.IsCovered(DateOf("1900-03-01")), _
            "covered early"
    'The open weekdays of each kind of weekend
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar("USNY", 11, Calendar)
        TEST_Harness.AssertEqualDouble "one-day-open", 6, Calendar.OpenPerWeek()
        TEST_Harness.AssertTrue "one-day-sunday", Calendar.IsWeekend(DateOf("2026-12-27")), _
            "one day sunday"
        TEST_Harness.AssertTrue "one-day-saturday", Not Calendar.IsWeekend(DateOf("2026-12-26")), _
            "not one day saturday"
        TEST_Harness.AssertTrue "covered-before", Not Calendar.IsCovered(DateOf("1999-12-31")), _
            "not covered before"
        TEST_Harness.AssertTrue "covered-after", Not Calendar.IsCovered(DateOf("2200-01-01")), _
            "not covered after"
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar("GBLO", "1111110", Calendar)
        TEST_Harness.AssertEqualDouble "six-days-open", 1, Calendar.OpenPerWeek()
        TEST_Harness.AssertTrue "six-days-sunday", Not Calendar.IsWeekend(DateOf("2026-12-27")), _
            "not six days sunday"
        TEST_Harness.AssertTrue "six-days-monday", Calendar.IsWeekend(DateOf("2026-12-28")), _
            "six days monday"
    'A weekend holiday is a holiday, not a second closed day
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar("EUTA", 1, Calendar)
        TEST_Harness.AssertTrue "weekend-holiday", Calendar.IsHoliday(DateOf("2026-12-26")), _
            "weekend holiday"
        TEST_Harness.AssertEqualDouble "count-weekend-holiday", 4, _
            Calendar.CountBusinessDays(DateOf("2026-12-25"), DateOf("2026-12-31"))
        Set Calendar = Nothing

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
'                       TEST WHETHER A DATE IS A HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   CALC-11: a date closed by any calendar of the joint calendar, a weekend day
'   included. 32 assertions.
'
' WHY THIS EXISTS
'   CALCULATION_CONTRACTS.md, CALC-11: a holiday on a weekend is still a
'   holiday, and a date outside the coverage is refused
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests dates under built-in calendars, joined calendars and user holidays,
'   then at the edges
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   HolidayText, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseHolidays"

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
    'Built-in calendars, joined calendars and user holidays
        TEST_Harness.AssertEqualText "EUTA-2026-12-25", "TRUE", HolidayText("EUTA", "2026-12-25")
        TEST_Harness.AssertEqualText "EUTA-2026-12-24", "FALSE", HolidayText("EUTA", "2026-12-24")
        TEST_Harness.AssertEqualText "EUTA-2026-12-26", "TRUE", HolidayText("EUTA", "2026-12-26")
        TEST_Harness.AssertEqualText "EUTA-2026-04-03", "TRUE", HolidayText("EUTA", "2026-04-03")
        TEST_Harness.AssertEqualText "EUTA-2026-04-06", "TRUE", HolidayText("EUTA", "2026-04-06")
        TEST_Harness.AssertEqualText "EUTA-2026-05-01", "TRUE", HolidayText("EUTA", "2026-05-01")
        TEST_Harness.AssertEqualText "TARGET-2027-01-01", "TRUE", _
            HolidayText("TARGET", "2027-01-01")
        TEST_Harness.AssertEqualText "USNY-2026-07-04", "TRUE", HolidayText("USNY", "2026-07-04")
        TEST_Harness.AssertEqualText "USNY-2026-07-03", "FALSE", HolidayText("USNY", "2026-07-03")
        TEST_Harness.AssertEqualText "USNY-2026-11-11", "TRUE", HolidayText("USNY", "2026-11-11")
        TEST_Harness.AssertEqualText "NYSE-2026-11-11", "FALSE", HolidayText("NYSE", "2026-11-11")
        TEST_Harness.AssertEqualText "USGS-2026-11-11", "TRUE", HolidayText("USGS", "2026-11-11")
        TEST_Harness.AssertEqualText "NYSE-2026-04-03", "TRUE", HolidayText("NYSE", "2026-04-03")
        TEST_Harness.AssertEqualText "GBLO-2027-12-27", "TRUE", HolidayText("GBLO", "2027-12-27")
        TEST_Harness.AssertEqualText "GBLO-2027-12-28", "TRUE", HolidayText("GBLO", "2027-12-28")
        TEST_Harness.AssertEqualText "EUTA-2026-08-31", "FALSE", HolidayText("EUTA", "2026-08-31")
        TEST_Harness.AssertEqualText "EUTA+GBLO-2026-08-31", "TRUE", _
            HolidayText("EUTA+GBLO", "2026-08-31")
        TEST_Harness.AssertEqualText "EUTA+USNY-2026-11-26", "TRUE", _
            HolidayText("EUTA+USNY", "2026-11-26")
        TEST_Harness.AssertEqualText "EUTA-and-2026-12-28-2026-12-28", "TRUE", _
            HolidayText("EUTA|2026-12-28", "2026-12-28")
        TEST_Harness.AssertEqualText "EUTA-and-2026-12-28-2026-12-29", "FALSE", _
            HolidayText("EUTA|2026-12-28", "2026-12-29")
        TEST_Harness.AssertEqualText "NONE-2026-12-25", "FALSE", HolidayText("NONE", "2026-12-25")
        TEST_Harness.AssertEqualText "NONE-and-2026-12-25-2026-12-25", "TRUE", _
            HolidayText("NONE|2026-12-25", "2026-12-25")
        TEST_Harness.AssertEqualText "2026-12-25-2026-12-25", "TRUE", _
            HolidayText("2026-12-25", "2026-12-25")
    'The edges of the window and of the coverage
        TEST_Harness.AssertEqualText "NONE-1900-03-01", "FALSE", HolidayText("NONE", "1900-03-01")
        TEST_Harness.AssertEqualText "NONE-9999-12-31", "FALSE", HolidayText("NONE", "9999-12-31")
        TEST_Harness.AssertEqualText "2250-01-01-2250-01-01", "TRUE", _
            HolidayText("2250-01-01", "2250-01-01")
        TEST_Harness.AssertEqualText "EUTA-2000-01-01", "TRUE", HolidayText("EUTA", "2000-01-01")
        TEST_Harness.AssertEqualText "EUTA-2199-12-31", "FALSE", HolidayText("EUTA", "2199-12-31")
        TEST_Harness.AssertEqualText "EUTA-1999-12-31", "!CALENDAR_COVERAGE", _
            HolidayText("EUTA", "1999-12-31")
        TEST_Harness.AssertEqualText "EUTA-2200-01-01", "!CALENDAR_COVERAGE", _
            HolidayText("EUTA", "2200-01-01")
        TEST_Harness.AssertEqualText "EUTA-and-2250-01-01-2250-01-01", "!CALENDAR_COVERAGE", _
            HolidayText("EUTA|2250-01-01", "2250-01-01")
        TEST_Harness.AssertEqualText "NONE+GBLO-1999-12-31", "!CALENDAR_COVERAGE", _
            HolidayText("NONE+GBLO", "1999-12-31")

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
'                    TEST WHETHER A DATE IS A BUSINESS DAY
'------------------------------------------------------------------------------
' PURPOSE
'   CALC-12: a date that is neither a weekend day nor a holiday, under each
'   kind of weekend. 21 assertions.
'
' WHY THIS EXISTS
'   CALCULATION_CONTRACTS.md, CALC-12: the weekend and the holidays close a day
'   independently
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Tests weekdays, weekend days and holidays under several weekends, then at
'   the edges
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   BusinessText, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseBusinessDays"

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
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-1", "TRUE", _
            BusinessText("EUTA", "2026-12-24", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-1", "FALSE", _
            BusinessText("EUTA", "2026-12-25", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-26-1", "FALSE", _
            BusinessText("EUTA", "2026-12-26", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-27-1", "FALSE", _
            BusinessText("EUTA", "2026-12-27", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-28-1", "TRUE", _
            BusinessText("EUTA", "2026-12-28", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-27-0000000", "TRUE", _
            BusinessText("EUTA", "2026-12-27", "0000000")
        TEST_Harness.AssertEqualText "EUTA-2026-12-26-0000000", "FALSE", _
            BusinessText("EUTA", "2026-12-26", "0000000")
        TEST_Harness.AssertEqualText "EUTA-2026-12-27-7", "TRUE", _
            BusinessText("EUTA", "2026-12-27", 7)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-7", "FALSE", _
            BusinessText("EUTA", "2026-12-25", 7)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-7", "TRUE", _
            BusinessText("EUTA", "2026-12-24", 7)
        TEST_Harness.AssertEqualText "NONE-2026-12-26-11", "TRUE", _
            BusinessText("NONE", "2026-12-26", 11)
        TEST_Harness.AssertEqualText "NONE-2026-12-27-11", "FALSE", _
            BusinessText("NONE", "2026-12-27", 11)
        TEST_Harness.AssertEqualText "NONE-2026-12-26-17", "FALSE", _
            BusinessText("NONE", "2026-12-26", 17)
        TEST_Harness.AssertEqualText "NONE-2026-12-23-0010001", "FALSE", _
            BusinessText("NONE", "2026-12-23", "0010001")
        TEST_Harness.AssertEqualText "USNY-2026-07-03-1", "TRUE", _
            BusinessText("USNY", "2026-07-03", 1)
        TEST_Harness.AssertEqualText "NYSE-2026-07-03-1", "FALSE", _
            BusinessText("NYSE", "2026-07-03", 1)
        TEST_Harness.AssertEqualText "GBLO-2027-12-28-1", "FALSE", _
            BusinessText("GBLO", "2027-12-28", 1)
        TEST_Harness.AssertEqualText "NONE-1900-03-01-1", "TRUE", _
            BusinessText("NONE", "1900-03-01", 1)
        TEST_Harness.AssertEqualText "NONE-9999-12-31-1", "TRUE", _
            BusinessText("NONE", "9999-12-31", 1)
        TEST_Harness.AssertEqualText "GBLO-1999-12-31-1", "!CALENDAR_COVERAGE", _
            BusinessText("GBLO", "1999-12-31", 1)
        TEST_Harness.AssertEqualText "2026-12-28-2026-12-28-1", "FALSE", _
            BusinessText("2026-12-28", "2026-12-28", 1)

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

Private Sub CaseAddBusinessDays()

'
'------------------------------------------------------------------------------
'                        SHIFT A DATE BY BUSINESS DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   CALC-13: the nth business day after or before a date, and the limits a walk
'   meets. 49 assertions.
'
' WHY THIS EXISTS
'   CALCULATION_CONTRACTS.md, CALC-13: a zero shift returns the date unchanged,
'   the start date is never counted, and a walk that leaves the coverage or the
'   window is refused
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shifts dates across holidays, month and year ends, by small and large
'   shifts, under several weekends, then to the limits
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   AddText, TEST_Harness
'
' NOTES
'   The published examples of WORKDAY.INTL (SRC-52) are 90 days after
'   2012-01-01 with weekend 11, 2012-04-14, and 30 days with weekend 17,
'   2012-02-05
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseAddBusinessDays"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "add-business-days"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-1-1", "2026-12-28", _
            AddText("EUTA", "2026-12-24", 1, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-28--1-1", "2026-12-24", _
            AddText("EUTA", "2026-12-28", -1, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-2-1", "2026-12-29", _
            AddText("EUTA", "2026-12-24", 2, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-0-1", "2026-12-25", _
            AddText("EUTA", "2026-12-25", 0, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-27-0-1", "2026-12-27", _
            AddText("EUTA", "2026-12-27", 0, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-1-1", "2026-12-28", _
            AddText("EUTA", "2026-12-25", 1, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25--1-1", "2026-12-24", _
            AddText("EUTA", "2026-12-25", -1, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-26-1-1", "2026-12-28", _
            AddText("NONE", "2026-12-26", 1, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-27--1-1", "2026-12-25", _
            AddText("NONE", "2026-12-27", -1, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-31-1-1", "2027-01-04", _
            AddText("EUTA", "2026-12-31", 1, 1)
        TEST_Harness.AssertEqualText "NONE-2027-02-26-1-1", "2027-03-01", _
            AddText("NONE", "2027-02-26", 1, 1)
        TEST_Harness.AssertEqualText "NONE-2028-02-28-1-1", "2028-02-29", _
            AddText("NONE", "2028-02-28", 1, 1)
        TEST_Harness.AssertEqualText "GBLO-2027-12-24-1-1", "2027-12-29", _
            AddText("GBLO", "2027-12-24", 1, 1)
        TEST_Harness.AssertEqualText "USNY+GBLO-2027-12-24-1-1", "2027-12-29", _
            AddText("USNY+GBLO", "2027-12-24", 1, 1)
        TEST_Harness.AssertEqualText "USGS-2026-12-24-1-1", "2026-12-28", _
            AddText("USGS", "2026-12-24", 1, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-17-250-1", "2027-12-02", _
            AddText("NONE", "2026-12-17", 250, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-17--250-1", "2026-01-01", _
            AddText("NONE", "2026-12-17", -250, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-17-10000-1", "2065-04-16", _
            AddText("NONE", "2026-12-17", 10000, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-17--10000-1", "1988-08-18", _
            AddText("NONE", "2026-12-17", -10000, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-17-1000-1", "2030-11-13", _
            AddText("EUTA", "2026-12-17", 1000, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-17--1000-1", "2023-01-18", _
            AddText("EUTA", "2026-12-17", -1000, 1)
        TEST_Harness.AssertEqualText "EUTA+USNY+GBLO-2026-12-17-500-1", "2029-01-02", _
            AddText("EUTA+USNY+GBLO", "2026-12-17", 500, 1)
        TEST_Harness.AssertEqualText "USGS-2026-12-17--300-1", "2025-10-03", _
            AddText("USGS", "2026-12-17", -300, 1)
        TEST_Harness.AssertEqualText "NONE-2012-01-01-90-11", "2012-04-14", _
            AddText("NONE", "2012-01-01", 90, 11)
        TEST_Harness.AssertEqualText "NONE-2012-01-01-30-17", "2012-02-05", _
            AddText("NONE", "2012-01-01", 30, 17)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-1-0000000", "2026-12-27", _
            AddText("EUTA", "2026-12-24", 1, "0000000")
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-3-0010001", "2026-12-31", _
            AddText("EUTA", "2026-12-24", 3, "0010001")
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-1-7", "2026-12-27", _
            AddText("EUTA", "2026-12-24", 1, 7)
        TEST_Harness.AssertEqualText "GBLO-2027-12-24-2-1111110", "2028-01-09", _
            AddText("GBLO", "2027-12-24", 2, "1111110")
        TEST_Harness.AssertEqualText "2026-12-28-2026-12-24-1-1", "2026-12-25", _
            AddText("2026-12-28", "2026-12-24", 1, 1)
        TEST_Harness.AssertEqualText "2026-12-28|2026-12-29-2026-12-30--2-1", "2026-12-24", _
            AddText("2026-12-28|2026-12-29", "2026-12-30", -2, 1)
        TEST_Harness.AssertEqualText "EUTA-2199-12-30-1-1", "2199-12-31", _
            AddText("EUTA", "2199-12-30", 1, 1)
        TEST_Harness.AssertEqualText "EUTA-2199-12-30-5-1", "!CALENDAR_COVERAGE", _
            AddText("EUTA", "2199-12-30", 5, 1)
        TEST_Harness.AssertEqualText "EUTA-2000-01-04--1-1", "2000-01-03", _
            AddText("EUTA", "2000-01-04", -1, 1)
        TEST_Harness.AssertEqualText "EUTA-2000-01-04--5-1", "!CALENDAR_COVERAGE", _
            AddText("EUTA", "2000-01-04", -5, 1)
        TEST_Harness.AssertEqualText "EUTA-2199-12-31-0-1", "2199-12-31", _
            AddText("EUTA", "2199-12-31", 0, 1)
        TEST_Harness.AssertEqualText "EUTA-1999-12-31-0-1", "!CALENDAR_COVERAGE", _
            AddText("EUTA", "1999-12-31", 0, 1)
        TEST_Harness.AssertEqualText "EUTA-2200-01-03-1-1", "!CALENDAR_COVERAGE", _
            AddText("EUTA", "2200-01-03", 1, 1)
        TEST_Harness.AssertEqualText "NONE-9999-12-30-1-1", "9999-12-31", _
            AddText("NONE", "9999-12-30", 1, 1)
        TEST_Harness.AssertEqualText "NONE-9999-12-30-2-1", "!RESULT_WINDOW", _
            AddText("NONE", "9999-12-30", 2, 1)
        TEST_Harness.AssertEqualText "NONE-9999-12-31-1-0000000", "!RESULT_WINDOW", _
            AddText("NONE", "9999-12-31", 1, "0000000")
        TEST_Harness.AssertEqualText "NONE-1900-03-02--1-1", "1900-03-01", _
            AddText("NONE", "1900-03-02", -1, 1)
        TEST_Harness.AssertEqualText "NONE-1900-03-01--1-1", "!RESULT_WINDOW", _
            AddText("NONE", "1900-03-01", -1, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-17-2147483647-1", "!RESULT_WINDOW", _
            AddText("NONE", "2026-12-17", 2147483647, 1)
        TEST_Harness.AssertEqualText "NONE-2026-12-17--2147483648-1", "!RESULT_WINDOW", _
            AddText("NONE", "2026-12-17", -2147483648, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-17-2147483647-1", "!CALENDAR_COVERAGE", _
            AddText("EUTA", "2026-12-17", 2147483647, 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-17--2147483648-1", "!CALENDAR_COVERAGE", _
            AddText("EUTA", "2026-12-17", -2147483648, 1)
        TEST_Harness.AssertEqualText "NONE-1900-03-01-2086000-0000000", "7611-06-09", _
            AddText("NONE", "1900-03-01", 2086000, "0000000")
        TEST_Harness.AssertEqualText "NONE-9999-12-31--2000000-1", "2333-11-10", _
            AddText("NONE", "9999-12-31", -2000000, 1)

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
'                  COUNT THE BUSINESS DAYS BETWEEN TWO DATES
'------------------------------------------------------------------------------
' PURPOSE
'   CALC-14: the business days after the start up to the end, negative when the
'   end comes first. 22 assertions.
'
' WHY THIS EXISTS
'   CALCULATION_CONTRACTS.md, CALC-14: the count is the shift that CALC-13
'   takes from the start to the end, so the two functions are inverse, unlike
'   NETWORKDAYS.INTL, which counts both ends
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Counts across holidays and weekends, in both directions, over long spans,
'   then at the edges
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   BetweenText, TEST_Harness
'
' NOTES
'   The published examples of NETWORKDAYS.INTL (SRC-53) count both ends: 22,
'   -21, 22 and 20. The counts here leave out the start, so they differ by one
'   when the start is a business day
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseBetween"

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
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-2026-12-28-1", "1", _
            BetweenText("EUTA", "2026-12-24", "2026-12-28", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-28-2026-12-24-1", "-1", _
            BetweenText("EUTA", "2026-12-28", "2026-12-24", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-2026-12-25-1", "0", _
            BetweenText("EUTA", "2026-12-25", "2026-12-25", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-2026-12-24-1", "0", _
            BetweenText("EUTA", "2026-12-24", "2026-12-24", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-2026-12-28-1", "1", _
            BetweenText("EUTA", "2026-12-25", "2026-12-28", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-28-2026-12-25-1", "0", _
            BetweenText("EUTA", "2026-12-28", "2026-12-25", 1)
        TEST_Harness.AssertEqualText "NONE-2006-01-01-2006-01-31-1", "22", _
            BetweenText("NONE", "2006-01-01", "2006-01-31", 1)
        TEST_Harness.AssertEqualText "NONE-2006-02-28-2006-01-31-1", "-20", _
            BetweenText("NONE", "2006-02-28", "2006-01-31", 1)
        TEST_Harness.AssertEqualText "2006-01-02|2006-01-16-2006-01-01-2006-02-01-7", "21", _
            BetweenText("2006-01-02|2006-01-16", "2006-01-01", "2006-02-01", 7)
        TEST_Harness.AssertEqualText "2006-01-02|2006-01-16-2006-01-01-2006-02-01-0010001", "20", _
            BetweenText("2006-01-02|2006-01-16", "2006-01-01", "2006-02-01", "0010001")
        TEST_Harness.AssertEqualText "EUTA+GBLO-2026-12-17-2027-12-31-1", "261", _
            BetweenText("EUTA+GBLO", "2026-12-17", "2027-12-31", 1)
        TEST_Harness.AssertEqualText "USNY-2026-01-01-2026-12-31-1", "251", _
            BetweenText("USNY", "2026-01-01", "2026-12-31", 1)
        TEST_Harness.AssertEqualText "NYSE-2026-12-31-2026-01-01-1", "-250", _
            BetweenText("NYSE", "2026-12-31", "2026-01-01", 1)
        TEST_Harness.AssertEqualText "USGS-2026-01-01-2026-12-31-11", "301", _
            BetweenText("USGS", "2026-01-01", "2026-12-31", 11)
        TEST_Harness.AssertEqualText "NONE-1900-03-01-9999-12-31-1", "2113146", _
            BetweenText("NONE", "1900-03-01", "9999-12-31", 1)
        TEST_Harness.AssertEqualText "NONE-9999-12-31-1900-03-01-1", "-2113146", _
            BetweenText("NONE", "9999-12-31", "1900-03-01", 1)
        TEST_Harness.AssertEqualText "NONE-1900-03-01-9999-12-31-0000000", "2958404", _
            BetweenText("NONE", "1900-03-01", "9999-12-31", "0000000")
        TEST_Harness.AssertEqualText "EUTA-2000-01-01-2199-12-31-1", "51204", _
            BetweenText("EUTA", "2000-01-01", "2199-12-31", 1)
        TEST_Harness.AssertEqualText "GBLO-2199-12-31-2000-01-01-17", "-60920", _
            BetweenText("GBLO", "2199-12-31", "2000-01-01", 17)
        TEST_Harness.AssertEqualText "EUTA-1999-12-31-2026-01-01-1", "!CALENDAR_COVERAGE", _
            BetweenText("EUTA", "1999-12-31", "2026-01-01", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-01-01-2200-01-01-1", "!CALENDAR_COVERAGE", _
            BetweenText("EUTA", "2026-01-01", "2200-01-01", 1)
        TEST_Harness.AssertEqualText "2026-12-28-2026-12-24-2026-12-31-1", "4", _
            BetweenText("2026-12-28", "2026-12-24", "2026-12-31", 1)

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

Private Sub CaseConvention()

'
'------------------------------------------------------------------------------
'                         READ THE CONVENTION ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Each token and alias of the convention argument, and every value that is
'   refused. 36 assertions.
'
' WHY THIS EXISTS
'   DATA_CONTRACT.md, Convention argument: a convention is read without letter
'   case and blanks before and after, and anything else is refused, never
'   guessed
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads tokens, aliases, padded and lower-case text, unknown text and other
'   types, and writes the token read
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   ConventionText, TEST_Harness
'
' NOTES
'   None
'
' UPDATED
'   2026-12-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseConvention"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "convention"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Each token and alias
        TEST_Harness.AssertEqualText "token-following", "FOLLOWING", ConventionText("FOLLOWING")
        TEST_Harness.AssertEqualText "token-f", "FOLLOWING", ConventionText("F")
        TEST_Harness.AssertEqualText "token-modfollowing", "MODFOLLOWING", _
            ConventionText("MODFOLLOWING")
        TEST_Harness.AssertEqualText "token-mf", "MODFOLLOWING", ConventionText("MF")
        TEST_Harness.AssertEqualText "token-modified-following", "MODFOLLOWING", _
            ConventionText("MODIFIED FOLLOWING")
        TEST_Harness.AssertEqualText "token-preceding", "PRECEDING", ConventionText("PRECEDING")
        TEST_Harness.AssertEqualText "token-p", "PRECEDING", ConventionText("P")
        TEST_Harness.AssertEqualText "token-modpreceding", "MODPRECEDING", _
            ConventionText("MODPRECEDING")
        TEST_Harness.AssertEqualText "token-mp", "MODPRECEDING", ConventionText("MP")
        TEST_Harness.AssertEqualText "token-modified-preceding", "MODPRECEDING", _
            ConventionText("MODIFIED PRECEDING")
        TEST_Harness.AssertEqualText "token-none", "NONE", ConventionText("NONE")
        TEST_Harness.AssertEqualText "token-unadjusted", "NONE", ConventionText("UNADJUSTED")
        TEST_Harness.AssertEqualText "token-u", "NONE", ConventionText("U")
    'Letter case and blanks before and after do not count
        TEST_Harness.AssertEqualText "lower-mf", "MODFOLLOWING", ConventionText("mf")
        TEST_Harness.AssertEqualText "mixed-modified-preceding", "MODPRECEDING", _
            ConventionText("Modified Preceding")
        TEST_Harness.AssertEqualText "lower-unadjusted", "NONE", ConventionText("unadjusted")
        TEST_Harness.AssertEqualText "padded-p", "PRECEDING", ConventionText("  p  ")
        TEST_Harness.AssertEqualText "padded-following", "FOLLOWING", ConventionText(" FOLLOWING ")
    'Text that is no token or alias
        TEST_Harness.AssertEqualText "text-empty", "!CONVENTION_UNKNOWN", ConventionText("")
        TEST_Harness.AssertEqualText "text-blank", "!CONVENTION_UNKNOWN", ConventionText("   ")
        TEST_Harness.AssertEqualText "text-follow", "!CONVENTION_UNKNOWN", ConventionText("FOLLOW")
        TEST_Harness.AssertEqualText "text-joined", "!CONVENTION_UNKNOWN", _
            ConventionText("MODIFIEDFOLLOWING")
        TEST_Harness.AssertEqualText "text-two-spaces", "!CONVENTION_UNKNOWN", _
            ConventionText("MODIFIED  FOLLOWING")
        TEST_Harness.AssertEqualText "text-spaced-alias", "!CONVENTION_UNKNOWN", _
            ConventionText("M F")
        TEST_Harness.AssertEqualText "text-nearest", "!CONVENTION_UNKNOWN", _
            ConventionText("NEAREST")
        TEST_Harness.AssertEqualText "text-frn", "!CONVENTION_UNKNOWN", ConventionText("FRN")
        TEST_Harness.AssertEqualText "text-digit", "!CONVENTION_UNKNOWN", ConventionText("1")
    'Values that are not text
        TEST_Harness.AssertEqualText "type-empty", "!SETTING_BLANK", ConventionText(Empty)
        TEST_Harness.AssertEqualText "type-number", "!CONVENTION_TYPE_REJECTED", ConventionText(1)
        TEST_Harness.AssertEqualText "type-zero", "!CONVENTION_TYPE_REJECTED", ConventionText(0)
        TEST_Harness.AssertEqualText "type-boolean", "!CONVENTION_TYPE_REJECTED", _
            ConventionText(True)
        TEST_Harness.AssertEqualText "type-null", "!CONVENTION_TYPE_REJECTED", ConventionText(Null)
        TEST_Harness.AssertEqualText "type-date", "!CONVENTION_TYPE_REJECTED", _
            ConventionText(VBA.DateSerial(2026, 12, 21))
        TEST_Harness.AssertEqualText "type-currency", "!CONVENTION_TYPE_REJECTED", _
            ConventionText(VBA.CCur(1))
        TEST_Harness.AssertEqualText "type-array", "!CONVENTION_TYPE_REJECTED", _
            ConventionText(Array("F"))
        TEST_Harness.AssertEqualText "type-error", "!CONVENTION_ERROR_PROPAGATED", _
            ConventionText(VBA.CVErr(2042))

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

Private Sub CaseRollDate()

'
'------------------------------------------------------------------------------
'                         ROLL A DATE BY A CONVENTION
'------------------------------------------------------------------------------
' PURPOSE
'   CALC-15: each convention on business days, holidays and weekends, at
'   month and year ends, and at the limits a walk meets. 78 assertions.
'
' WHY THIS EXISTS
'   CALCULATION_CONTRACTS.md, CALC-15: a business day is kept, NONE keeps a
'   closed day, the modified conventions turn back at a month end, and the
'   fallback is not limited to the month
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Rolls dates under each convention, then on a month with no business day,
'   at the coverage and window limits, and on closed dates drawn once with a
'   fixed seed
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   RollText, TEST_Harness
'
' NOTES
'   A modified convention looks only to its month's end or start before it
'   falls back (Decision (#92)), so that EUTA-2199-12-31-MF-1111110 is a date
'   while EUTA-2199-12-31-F-1111110 leaves the coverage
'
' UPDATED
'   2026-12-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseRollDate"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "roll-date"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A business day is kept under every convention (step 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-F-1", "2026-12-24", _
            RollText("EUTA", "2026-12-24", "F", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-MF-1", "2026-12-24", _
            RollText("EUTA", "2026-12-24", "MF", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-P-1", "2026-12-24", _
            RollText("EUTA", "2026-12-24", "P", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-MP-1", "2026-12-24", _
            RollText("EUTA", "2026-12-24", "MP", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-24-NONE-1", "2026-12-24", _
            RollText("EUTA", "2026-12-24", "NONE", 1)
    'A holiday under each convention; NONE keeps it (steps 2 to 6)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-F-1", "2026-12-28", _
            RollText("EUTA", "2026-12-25", "F", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-MF-1", "2026-12-28", _
            RollText("EUTA", "2026-12-25", "MF", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-P-1", "2026-12-24", _
            RollText("EUTA", "2026-12-25", "P", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-MP-1", "2026-12-24", _
            RollText("EUTA", "2026-12-25", "MP", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-NONE-1", "2026-12-25", _
            RollText("EUTA", "2026-12-25", "NONE", 1)
    'A weekend at a month end: the modified conventions stay in the month
        TEST_Harness.AssertEqualText "NONE-2026-01-31-F-1", "2026-02-02", _
            RollText("NONE", "2026-01-31", "F", 1)
        TEST_Harness.AssertEqualText "NONE-2026-01-31-MF-1", "2026-01-30", _
            RollText("NONE", "2026-01-31", "MF", 1)
        TEST_Harness.AssertEqualText "NONE-2026-01-31-P-1", "2026-01-30", _
            RollText("NONE", "2026-01-31", "P", 1)
        TEST_Harness.AssertEqualText "NONE-2026-01-31-MP-1", "2026-01-30", _
            RollText("NONE", "2026-01-31", "MP", 1)
        TEST_Harness.AssertEqualText "NONE-2026-05-31-F-1", "2026-06-01", _
            RollText("NONE", "2026-05-31", "F", 1)
        TEST_Harness.AssertEqualText "NONE-2026-05-31-MF-1", "2026-05-29", _
            RollText("NONE", "2026-05-31", "MF", 1)
    'A weekend at a month start
        TEST_Harness.AssertEqualText "NONE-2026-08-01-F-1", "2026-08-03", _
            RollText("NONE", "2026-08-01", "F", 1)
        TEST_Harness.AssertEqualText "NONE-2026-08-01-MF-1", "2026-08-03", _
            RollText("NONE", "2026-08-01", "MF", 1)
        TEST_Harness.AssertEqualText "NONE-2026-08-01-P-1", "2026-07-31", _
            RollText("NONE", "2026-08-01", "P", 1)
        TEST_Harness.AssertEqualText "NONE-2026-08-01-MP-1", "2026-08-03", _
            RollText("NONE", "2026-08-01", "MP", 1)
    'A holiday on the first of a month and of a year
        TEST_Harness.AssertEqualText "EUTA-2026-05-01-P-1", "2026-04-30", _
            RollText("EUTA", "2026-05-01", "P", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-05-01-MP-1", "2026-05-04", _
            RollText("EUTA", "2026-05-01", "MP", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-05-01-MF-1", "2026-05-04", _
            RollText("EUTA", "2026-05-01", "MF", 1)
        TEST_Harness.AssertEqualText "EUTA-2027-01-01-F-1", "2027-01-04", _
            RollText("EUTA", "2027-01-01", "F", 1)
        TEST_Harness.AssertEqualText "EUTA-2027-01-01-MF-1", "2027-01-04", _
            RollText("EUTA", "2027-01-01", "MF", 1)
        TEST_Harness.AssertEqualText "EUTA-2027-01-01-P-1", "2026-12-31", _
            RollText("EUTA", "2027-01-01", "P", 1)
        TEST_Harness.AssertEqualText "EUTA-2027-01-01-MP-1", "2027-01-04", _
            RollText("EUTA", "2027-01-01", "MP", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-01-01-P-1", "2025-12-31", _
            RollText("EUTA", "2026-01-01", "P", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-01-01-MP-1", "2026-01-02", _
            RollText("EUTA", "2026-01-01", "MP", 1)
    'Runs of holidays, joint calendars and user lists
        TEST_Harness.AssertEqualText "EUTA-2026-04-03-F-1", "2026-04-07", _
            RollText("EUTA", "2026-04-03", "F", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-04-06-P-1", "2026-04-02", _
            RollText("EUTA", "2026-04-06", "P", 1)
        TEST_Harness.AssertEqualText "GBLO-2027-12-27-MF-1", "2027-12-29", _
            RollText("GBLO", "2027-12-27", "MF", 1)
        TEST_Harness.AssertEqualText "GBLO-2027-12-27-P-1", "2027-12-24", _
            RollText("GBLO", "2027-12-27", "P", 1)
        TEST_Harness.AssertEqualText "USNY-2027-11-25-F-1", "2027-11-26", _
            RollText("USNY", "2027-11-25", "F", 1)
        TEST_Harness.AssertEqualText "USNY+GBLO-2027-12-25-MF-1", "2027-12-29", _
            RollText("USNY+GBLO", "2027-12-25", "MF", 1)
        TEST_Harness.AssertEqualText "EUTA|2026-12-28-2026-12-25-F-1", "2026-12-29", _
            RollText("EUTA|2026-12-28", "2026-12-25", "F", 1)
        TEST_Harness.AssertEqualText "2026-12-31-2026-12-31-MF-1", "2026-12-30", _
            RollText("2026-12-31", "2026-12-31", "MF", 1)
    'Aliases and letter case reach the same convention
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-following-1", "2026-12-28", _
            RollText("EUTA", "2026-12-25", "following", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-Modified_Preceding-1", "2026-12-24", _
            RollText("EUTA", "2026-12-25", "Modified Preceding", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-unadjusted-1", "2026-12-25", _
            RollText("EUTA", "2026-12-25", "unadjusted", 1)
    'Other weekends
        TEST_Harness.AssertEqualText "NONE-2026-12-25-F-7", "2026-12-27", _
            RollText("NONE", "2026-12-25", "F", 7)
        TEST_Harness.AssertEqualText "NONE-2026-12-26-P-7", "2026-12-24", _
            RollText("NONE", "2026-12-26", "P", 7)
        TEST_Harness.AssertEqualText "NONE-2026-12-27-MP-11", "2026-12-26", _
            RollText("NONE", "2026-12-27", "MP", 11)
        TEST_Harness.AssertEqualText "NONE-2026-12-29-MF-1111110", "2026-12-27", _
            RollText("NONE", "2026-12-29", "MF", "1111110")
        TEST_Harness.AssertEqualText "NONE-2026-12-29-F-1111110", "2027-01-03", _
            RollText("NONE", "2026-12-29", "F", "1111110")
    'A month with no business day: the fallback leaves the month (step 7)
        TEST_Harness.AssertEqualText "FEB-2026-02-10-F-1111110", "2026-03-01", _
            RollText("2026-02-01|2026-02-08|2026-02-15|2026-02-22", "2026-02-10", "F", "1111110")
        TEST_Harness.AssertEqualText "FEB-2026-02-10-MF-1111110", "2026-01-25", _
            RollText("2026-02-01|2026-02-08|2026-02-15|2026-02-22", "2026-02-10", "MF", "1111110")
        TEST_Harness.AssertEqualText "FEB-2026-02-10-P-1111110", "2026-01-25", _
            RollText("2026-02-01|2026-02-08|2026-02-15|2026-02-22", "2026-02-10", "P", "1111110")
        TEST_Harness.AssertEqualText "FEB-2026-02-10-MP-1111110", "2026-03-01", _
            RollText("2026-02-01|2026-02-08|2026-02-15|2026-02-22", "2026-02-10", "MP", "1111110")
    'The limits: the coverage and the window
        TEST_Harness.AssertEqualText "EUTA-2199-12-31-F-1111110", "!CALENDAR_COVERAGE", _
            RollText("EUTA", "2199-12-31", "F", "1111110")
        TEST_Harness.AssertEqualText "EUTA-2199-12-31-MF-1111110", "2199-12-29", _
            RollText("EUTA", "2199-12-31", "MF", "1111110")
        TEST_Harness.AssertEqualText "EUTA-2000-01-01-P-1", "!CALENDAR_COVERAGE", _
            RollText("EUTA", "2000-01-01", "P", 1)
        TEST_Harness.AssertEqualText "EUTA-2000-01-01-MP-1", "2000-01-03", _
            RollText("EUTA", "2000-01-01", "MP", 1)
        TEST_Harness.AssertEqualText "EUTA-1999-12-31-NONE-1", "!CALENDAR_COVERAGE", _
            RollText("EUTA", "1999-12-31", "NONE", 1)
        TEST_Harness.AssertEqualText "EUTA-2200-01-01-F-1", "!CALENDAR_COVERAGE", _
            RollText("EUTA", "2200-01-01", "F", 1)
        TEST_Harness.AssertEqualText "NONE-9999-12-31-F-0000100", "!RESULT_WINDOW", _
            RollText("NONE", "9999-12-31", "F", "0000100")
        TEST_Harness.AssertEqualText "NONE-9999-12-31-MF-0000100", "9999-12-30", _
            RollText("NONE", "9999-12-31", "MF", "0000100")
        TEST_Harness.AssertEqualText "NONE-9999-12-31-MF-0111111", "9999-12-27", _
            RollText("NONE", "9999-12-31", "MF", "0111111")
        TEST_Harness.AssertEqualText "NONE-1900-03-01-P-1011111", "!RESULT_WINDOW", _
            RollText("NONE", "1900-03-01", "P", "1011111")
        TEST_Harness.AssertEqualText "NONE-1900-03-01-MP-1011111", "1900-03-06", _
            RollText("NONE", "1900-03-01", "MP", "1011111")
    'A convention that is not read stops the roll
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-NEAREST-1", "!CONVENTION_UNKNOWN", _
            RollText("EUTA", "2026-12-25", "NEAREST", 1)
        TEST_Harness.AssertEqualText "EUTA-2026-12-25-empty-1", "!CONVENTION_UNKNOWN", _
            RollText("EUTA", "2026-12-25", "", 1)
    'Closed dates drawn once with a fixed seed
        TEST_Harness.AssertEqualText "sample-01", "2131-10-23", _
            RollText("GBLO", "2131-10-22", "MF", 2)
        TEST_Harness.AssertEqualText "sample-02", "2074-01-19", _
            RollText("USNY+GBLO", "2074-01-20", "P", "1101011")
        TEST_Harness.AssertEqualText "sample-03", "2150-11-22", _
            RollText("GBLO", "2150-11-21", "MF", 17)
        TEST_Harness.AssertEqualText "sample-04", "2165-06-21", _
            RollText("USGS", "2165-06-22", "P", 1)
        TEST_Harness.AssertEqualText "sample-05", "2023-08-16", _
            RollText("USGS", "2023-08-17", "MP", "1101011")
        TEST_Harness.AssertEqualText "sample-06", "2050-05-10", _
            RollText("EUTA", "2050-05-09", "MF", 2)
        TEST_Harness.AssertEqualText "sample-07", "2006-03-24", _
            RollText("EUTA|2026-12-28|2027-01-04", "2006-03-28", "P", "1101011")
        TEST_Harness.AssertEqualText "sample-08", "2141-11-20", _
            RollText("EUTA", "2141-11-19", "F", 1)
        TEST_Harness.AssertEqualText "sample-09", "2195-02-07", _
            RollText("USNY+GBLO", "2195-02-09", "P", 2)
        TEST_Harness.AssertEqualText "sample-10", "2114-03-17", _
            RollText("NYSE", "2114-03-19", "MP", 2)
        TEST_Harness.AssertEqualText "sample-11", "2097-10-04", _
            RollText("EUTA", "2097-10-08", "MP", "1101011")
        TEST_Harness.AssertEqualText "sample-12", "2178-11-16", _
            RollText("EUTA|2026-12-28|2027-01-04", "2178-11-15", "F", 11)
        TEST_Harness.AssertEqualText "sample-13", "2170-04-09", _
            RollText("EUTA|2026-12-28|2027-01-04", "2170-04-07", "F", 1)
        TEST_Harness.AssertEqualText "sample-14", "2003-03-17", _
            RollText("GBLO", "2003-03-15", "F", 1)
        TEST_Harness.AssertEqualText "sample-15", "2136-04-13", _
            RollText("NYSE", "2136-04-16", "MP", "1101011")
        TEST_Harness.AssertEqualText "sample-16", "2108-06-29", _
            RollText("NYSE", "2108-06-30", "MP", 1)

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
'                          NAME THE HOLIDAY ON A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   CALC-16 steps 3 and 4: the name of a built-in holiday, a user holiday's
'   description or User holiday, joined over the calendars that close the
'   date. 25 assertions.
'
' WHY THIS EXISTS
'   CALCULATION_CONTRACTS.md, CALC-16: one name per holiday in every
'   calendar, different names in the order the calendars are given, and
'   empty text on a day no calendar closes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Names dates under built-in calendars, joint calendars and user lists, in
'   several orders, then at the edges
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   NameText, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseHolidayNames"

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
    'Built-in calendars: a holiday, an open day, and a weekend day closed or open
        TEST_Harness.AssertEqualText "euta-christmas", "Christmas Day", _
            NameText("EUTA", "2026-12-25")
        TEST_Harness.AssertEqualText "euta-open", "", _
            NameText("EUTA", "2026-12-24")
        TEST_Harness.AssertEqualText "euta-saturday-holiday", "Boxing Day", _
            NameText("EUTA", "2026-12-26")
        TEST_Harness.AssertEqualText "euta-sunday-open", "", _
            NameText("EUTA", "2026-12-27")
    'One name per holiday, whichever calendars close it
        TEST_Harness.AssertEqualText "usny-washington", "Washington's Birthday", _
            NameText("USNY", "2027-02-15")
        TEST_Harness.AssertEqualText "usny-nyse-once", "Washington's Birthday", _
            NameText("USNY|NYSE", "2027-02-15")
        TEST_Harness.AssertEqualText "usny-nyse-one-closes", "Veterans Day", _
            NameText("USNY+NYSE", "2026-11-11")
        TEST_Harness.AssertEqualText "gblo-observed", "Christmas Day (observed)", _
            NameText("GBLO", "2027-12-27")
        TEST_Harness.AssertEqualText "gblo-boxing-observed", "Boxing Day (observed)", _
            NameText("GBLO", "2026-12-28")
        TEST_Harness.AssertEqualText "euta-gblo-same-name", "Christmas Day", _
            NameText("EUTA|GBLO", "2026-12-25")
    'Different names, joined in the order the calendars are given
        TEST_Harness.AssertEqualText "usny-gblo-joined", "Memorial Day; Spring Bank Holiday", _
            NameText("USNY+GBLO", "2027-05-31")
        TEST_Harness.AssertEqualText "gblo-usny-joined", "Spring Bank Holiday; Memorial Day", _
            NameText("GBLO|USNY", "2027-05-31")
    'A user holiday's description, User holiday, and the list's place in the order
        TEST_Harness.AssertEqualText "user-description", "Office closed", _
            NameText("2026-12-24=Office closed", "2026-12-24")
        TEST_Harness.AssertEqualText "user-no-description", "User holiday", _
            NameText("2026-12-24", "2026-12-24")
        TEST_Harness.AssertEqualText "user-first", "Office; Memorial Day", _
            NameText("2027-05-31=Office|USNY", "2027-05-31")
        TEST_Harness.AssertEqualText "user-last", "Memorial Day; Office", _
            NameText("USNY|2027-05-31=Office", "2027-05-31")
        TEST_Harness.AssertEqualText "user-between", "Memorial Day; Office; Spring Bank Holiday", _
            NameText("USNY|2027-05-31=Office|GBLO", "2027-05-31")
        TEST_Harness.AssertEqualText "user-at-first-holiday", "Memorial Day; Office; Spring Bank Holiday", _
            NameText("USNY|2026-01-02=Other|GBLO|2027-05-31=Office", "2027-05-31")
        TEST_Harness.AssertEqualText "user-same-name", "Christmas Day", _
            NameText("EUTA|2026-12-25=Christmas Day", "2026-12-25")
        TEST_Harness.AssertEqualText "user-repeat-keeps-first", "First", _
            NameText("2026-12-24=First|2026-12-24=Second", "2026-12-24")
    'NONE, the window and the coverage
        TEST_Harness.AssertEqualText "none", "", _
            NameText("NONE", "2026-12-25")
        TEST_Harness.AssertEqualText "none-window-last", "", _
            NameText("NONE", "9999-12-31")
        TEST_Harness.AssertEqualText "user-outside-coverage", "Far", _
            NameText("2250-01-01=Far", "2250-01-01")
        TEST_Harness.AssertEqualText "euta-before-coverage", "!CALENDAR_COVERAGE", _
            NameText("EUTA", "1999-12-31")
        TEST_Harness.AssertEqualText "euta-user-after-coverage", "!CALENDAR_COVERAGE", _
            NameText("EUTA|2250-01-01", "2250-01-01")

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

Private Sub CaseListHolidays()

'
'------------------------------------------------------------------------------
'                     LIST THE HOLIDAYS BETWEEN TWO DATES
'------------------------------------------------------------------------------
' PURPOSE
'   CALC-16 steps 5 and 6: the holidays from one date to another with their
'   names, HOLIDAYS_NONE, the coverage of both ends and the common cap.
'   19 assertions.
'
' WHY THIS EXISTS
'   CALCULATION_CONTRACTS.md, CALC-16: an empty or reversed range cannot
'   spill, and a list longer than two columns allow under the cap is
'   refused
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Lists ranges under built-in calendars, joint calendars and user lists,
'   then at the edges of the coverage, then at the cap
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   ListText, CapacityText, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseListHolidays"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "list-holidays"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A built-in calendar's holidays, both ends included, a weekend holiday listed
        TEST_Harness.AssertEqualText "euta-2026", "2026-01-01=New Year's Day|2026-04-03=Good Friday|2026-04-06=Easter Monday|2026-05-01=Labour Day|2026-12-25=Christmas Day|2026-12-26=Boxing Day", _
            ListText("EUTA", "2026-01-01", "2026-12-31")
        TEST_Harness.AssertEqualText "one-open-day", "!HOLIDAYS_NONE", _
            ListText("EUTA", "2026-12-24", "2026-12-24")
        TEST_Harness.AssertEqualText "reversed", "!HOLIDAYS_NONE", _
            ListText("EUTA", "2026-12-31", "2026-01-01")
        TEST_Harness.AssertEqualText "saturday-holiday", "2026-12-26=Boxing Day", _
            ListText("EUTA", "2026-12-26", "2026-12-26")
    'Names joined over calendars, across a year end, and one calendar of two closing
        TEST_Harness.AssertEqualText "joined-names", "2027-05-03=Early May Bank Holiday|2027-05-31=Memorial Day; Spring Bank Holiday", _
            ListText("USNY|GBLO", "2027-05-01", "2027-05-31")
        TEST_Harness.AssertEqualText "across-year-end", "2026-12-25=Christmas Day|2026-12-26=Boxing Day|2027-01-01=New Year's Day", _
            ListText("EUTA", "2026-12-25", "2027-01-01")
        TEST_Harness.AssertEqualText "one-closes", "2026-11-11=Veterans Day|2026-11-26=Thanksgiving Day", _
            ListText("USNY+NYSE", "2026-11-01", "2026-11-30")
    'User holidays, alone or with a built-in calendar, over the whole window
        TEST_Harness.AssertEqualText "user-and-euta", "2026-12-24=Office|2026-12-25=Christmas Day|2026-12-26=Boxing Day", _
            ListText("EUTA|2026-12-24=Office", "2026-12-24", "2026-12-26")
        TEST_Harness.AssertEqualText "user-window", "1900-03-01=Start|9999-12-31=End", _
            ListText("1900-03-01=Start|9999-12-31=End", "1900-03-01", "9999-12-31")
        TEST_Harness.AssertEqualText "none-and-user", "2026-12-25=User holiday", _
            ListText("NONE|2026-12-25", "1900-03-01", "9999-12-31")
        TEST_Harness.AssertEqualText "user-repeat", "2026-12-28=User holiday", _
            ListText("2026-12-28|2026-12-28=X", "2026-12-01", "2026-12-31")
    'No holiday to list
        TEST_Harness.AssertEqualText "none", "!HOLIDAYS_NONE", _
            ListText("NONE", "2026-01-01", "2026-12-31")
    'The edges of the coverage, judged at both ends before the range
        TEST_Harness.AssertEqualText "coverage-first", "2000-01-01=New Year's Day", _
            ListText("EUTA", "2000-01-01", "2000-01-01")
        TEST_Harness.AssertEqualText "coverage-last", "2199-12-25=Christmas Day|2199-12-26=Boxing Day", _
            ListText("EUTA", "2199-12-25", "2199-12-31")
        TEST_Harness.AssertEqualText "start-before-coverage", "!CALENDAR_COVERAGE", _
            ListText("EUTA", "1999-12-31", "2000-01-03")
        TEST_Harness.AssertEqualText "end-after-coverage", "!CALENDAR_COVERAGE", _
            ListText("EUTA", "2199-12-31", "2200-01-01")
        TEST_Harness.AssertEqualText "reversed-outside-coverage", "!CALENDAR_COVERAGE", _
            ListText("EUTA", "2200-01-01", "2026-01-01")
    'Two columns of 50,000 rows fit under the common cap, and of 50,001 do not
        TEST_Harness.AssertEqualText "capacity-fits", "50000", CapacityText(50000)
        TEST_Harness.AssertEqualText "capacity-exceeded", "!CAPACITY_EXCEEDED", CapacityText(50001)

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

Private Sub CaseListMatchesCore()

'
'------------------------------------------------------------------------------
'                    LIST THE CLOSED DAYS OF EVERY CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   The holiday list of each built-in calendar is, year by year over the
'   whole coverage, the closed days and names of CORE_Calendars. 5
'   assertions.
'
' WHY THIS EXISTS
'   #93: the closed-day list must match the core for every built-in
'   calendar on the tested years
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Lists each year of each built-in calendar and compares it with
'   CORE_Calendars.TryClosedDays
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   MatchText, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseListMatchesCore"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "list-matches-core"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Every built-in calendar, every covered year
        TEST_Harness.AssertEqualText "EUTA", "MATCH", MatchText("EUTA")
        TEST_Harness.AssertEqualText "USNY", "MATCH", MatchText("USNY")
        TEST_Harness.AssertEqualText "USGS", "MATCH", MatchText("USGS")
        TEST_Harness.AssertEqualText "NYSE", "MATCH", MatchText("NYSE")
        TEST_Harness.AssertEqualText "GBLO", "MATCH", MatchText("GBLO")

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

Private Sub CaseSamples()

'
'------------------------------------------------------------------------------
'                       SHIFT AND COUNT ON SAMPLED DATES
'------------------------------------------------------------------------------
' PURPOSE
'   Shifts and counts on dates, shifts, calendars and weekends drawn once with
'   a fixed seed. 40 assertions.
'
' WHY THIS EXISTS
'   The core counts whole weeks and bisects, where the reference walks day by
'   day: dates that no one chose by hand reach the branches the hand-written
'   cases may miss
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shifts each sampled date, counts back from the result, and counts sampled
'   spans
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   AddText, BetweenText, TEST_Harness
'
' NOTES
'   The samples were drawn once, with a fixed seed, and written here as
'   literals; tests/test_business_day_reference.py recomputes each value
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseSamples"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "samples"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Shifts of sampled dates
        TEST_Harness.AssertEqualText "add-01", "2062-08-07", _
            AddText("USNY", "2061-11-09", 260, "0000000")
        TEST_Harness.AssertEqualText "add-02", "2156-05-20", _
            AddText("USGS", "2164-09-16", -2500, 17)
        TEST_Harness.AssertEqualText "add-03", "2154-10-21", _
            AddText("NONE", "2164-05-20", -2500, "0010001")
        TEST_Harness.AssertEqualText "add-04", "2067-03-09", AddText("GBLO", "2067-06-05", -63, 2)
        TEST_Harness.AssertEqualText "add-05", "2088-01-16", _
            AddText("EUTA+GBLO", "2078-02-21", 2500, "0010001")
        TEST_Harness.AssertEqualText "add-06", "2040-10-24", AddText("NYSE", "2032-07-21", 2500, 17)
        TEST_Harness.AssertEqualText "add-07", "2196-01-25", _
            AddText("USNY", "2195-01-11", 260, "0010001")
        TEST_Harness.AssertEqualText "add-08", "2125-05-03", AddText("GBLO", "2125-04-06", 21, 17)
        TEST_Harness.AssertEqualText "add-09", "2062-03-19", _
            AddText("EUTA|2026-12-28|2027-01-04", "2062-03-25", -5, 17)
        TEST_Harness.AssertEqualText "add-10", "2133-04-05", AddText("USGS", "2134-02-16", -260, 17)
        TEST_Harness.AssertEqualText "add-11", "2104-11-08", _
            AddText("EUTA|2026-12-28|2027-01-04", "2095-02-19", 2500, 2)
        TEST_Harness.AssertEqualText "add-12", "2021-06-23", _
            AddText("EUTA", "2021-04-11", 21, "1101011")
        TEST_Harness.AssertEqualText "add-13", "2192-10-05", _
            AddText("USNY+GBLO+EUTA", "2192-10-10", -2, 1)
        TEST_Harness.AssertEqualText "add-14", "2156-08-11", _
            AddText("USNY", "2156-06-01", 21, "1101011")
        TEST_Harness.AssertEqualText "add-15", "2151-02-03", _
            AddText("GBLO", "2126-09-10", 2500, "1101011")
        TEST_Harness.AssertEqualText "add-16", "2160-02-26", _
            AddText("USGS", "2159-05-31", 260, "0000000")
        TEST_Harness.AssertEqualText "add-17", "2073-09-14", _
            AddText("EUTA+GBLO", "2072-09-03", 260, "0010001")
        TEST_Harness.AssertEqualText "add-18", "2126-10-24", _
            AddText("EUTA+GBLO", "2126-10-22", 1, "0010001")
        TEST_Harness.AssertEqualText "add-19", "2183-10-20", _
            AddText("USNY+GBLO+EUTA", "2183-10-10", 5, 1)
        TEST_Harness.AssertEqualText "add-20", "2197-08-04", _
            AddText("NYSE", "2197-08-01", 2, "1101011")
        TEST_Harness.AssertEqualText "add-21", "2016-09-26", AddText("USNY", "2016-09-25", 1, 17)
        TEST_Harness.AssertEqualText "add-22", "2057-02-21", _
            AddText("EUTA+GBLO", "2057-02-18", 1, "1101011")
        TEST_Harness.AssertEqualText "add-23", "2180-11-29", _
            AddText("USNY+GBLO+EUTA", "2180-11-21", 5, 1)
        TEST_Harness.AssertEqualText "add-24", "2134-01-05", AddText("NYSE", "2134-01-06", -1, 11)
    'Counts of sampled spans
        TEST_Harness.AssertEqualText "between-01", "457", _
            BetweenText("USNY+GBLO+EUTA", "2087-11-10", "2089-08-30", 2)
        TEST_Harness.AssertEqualText "between-02", "-622", _
            BetweenText("EUTA|2026-12-28|2027-01-04", "2075-02-08", "2073-01-30", 17)
        TEST_Harness.AssertEqualText "between-03", "-507", _
            BetweenText("GBLO", "2109-11-14", "2104-12-04", "1101011")
        TEST_Harness.AssertEqualText "between-04", "-2056", _
            BetweenText("USGS", "2053-10-30", "2045-08-02", 1)
        TEST_Harness.AssertEqualText "between-05", "-192", _
            BetweenText("USNY+GBLO+EUTA", "2035-06-25", "2034-09-11", 1)
        TEST_Harness.AssertEqualText "between-06", "937", _
            BetweenText("USNY+GBLO+EUTA", "2165-09-18", "2168-11-16", 11)
        TEST_Harness.AssertEqualText "between-07", "-365", _
            BetweenText("EUTA+GBLO", "2188-08-04", "2187-02-22", "0010001")
        TEST_Harness.AssertEqualText "between-08", "643", _
            BetweenText("NYSE", "2094-12-06", "2097-06-10", 2)
        TEST_Harness.AssertEqualText "between-09", "-2320", _
            BetweenText("USGS", "2141-06-28", "2132-03-05", 1)
        TEST_Harness.AssertEqualText "between-10", "-391", _
            BetweenText("USGS", "2186-10-21", "2185-04-16", 2)
        TEST_Harness.AssertEqualText "between-11", "506", _
            BetweenText("EUTA+GBLO", "2168-07-02", "2170-02-27", 11)
        TEST_Harness.AssertEqualText "between-12", "-1017", _
            BetweenText("USNY", "2101-11-18", "2097-11-02", 7)
        TEST_Harness.AssertEqualText "between-13", "-2207", _
            BetweenText("USNY", "2044-02-10", "2035-06-23", 2)
        TEST_Harness.AssertEqualText "between-14", "1641", _
            BetweenText("EUTA|2026-12-28|2027-01-04", "2078-04-28", "2084-09-22", "0010001")
        TEST_Harness.AssertEqualText "between-15", "25", _
            BetweenText("USGS", "2005-08-07", "2005-09-06", 11)
        TEST_Harness.AssertEqualText "between-16", "393", _
            BetweenText("EUTA|2026-12-28|2027-01-04", "2037-03-05", "2038-04-08", "0000000")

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

Private Sub CaseReuse()

'
'------------------------------------------------------------------------------
'                       REUSE ONE CALENDAR ACROSS YEARS
'------------------------------------------------------------------------------
' PURPOSE
'   One calendar answers queries in any order of years as a new calendar
'   answers each. 13 assertions.
'
' WHY THIS EXISTS
'   CJointCalendar builds each year when it is first asked for and keeps it for
'   the call: a year built for one query must not change the answer of another
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks one calendar about late, early and middle years in turn, and compares
'   each answer with that of a calendar built for it alone
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   BuildCalendar, HolidayOn, BusinessOn, AddOn, BetweenOn, HolidayText,
'   BusinessText, AddText, BetweenText, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseReuse"

    Dim Calendar        As CJointCalendar   'The calendar shared by every query
    Dim Outcome         As String           'Outcome of reading it

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "reuse"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'One calendar for every query
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar("EUTA+GBLO|2150-06-01", 1, Calendar)
        TEST_Harness.AssertEqualText "read", "", Outcome
    'Late, early and middle years in turn
        TEST_Harness.AssertEqualText "holiday-2150-06-01", HolidayText("EUTA+GBLO|2150-06-01", "2150-06-01"), _
            HolidayOn(Calendar, "2150-06-01")
        TEST_Harness.AssertEqualText "holiday-2001-12-26", HolidayText("EUTA+GBLO|2150-06-01", "2001-12-26"), _
            HolidayOn(Calendar, "2001-12-26")
        TEST_Harness.AssertEqualText "business-2099-12-28", BusinessText("EUTA+GBLO|2150-06-01", "2099-12-28", 1), _
            BusinessOn(Calendar, "2099-12-28")
        TEST_Harness.AssertEqualText "add-2150-05-29", AddText("EUTA+GBLO|2150-06-01", "2150-05-29", 3, 1), _
            AddOn(Calendar, "2150-05-29", 3)
        TEST_Harness.AssertEqualText "between-2003-01-01", BetweenText("EUTA+GBLO|2150-06-01", "2003-01-01", "2180-12-31", 1), _
            BetweenOn(Calendar, "2003-01-01", "2180-12-31")
        TEST_Harness.AssertEqualText "holiday-2150-12-25", HolidayText("EUTA+GBLO|2150-06-01", "2150-12-25"), _
            HolidayOn(Calendar, "2150-12-25")
        TEST_Harness.AssertEqualText "add-2003-12-24", AddText("EUTA+GBLO|2150-06-01", "2003-12-24", -40, 1), _
            AddOn(Calendar, "2003-12-24", -40)
        TEST_Harness.AssertEqualText "business-2001-12-26", BusinessText("EUTA+GBLO|2150-06-01", "2001-12-26", 1), _
            BusinessOn(Calendar, "2001-12-26")
        TEST_Harness.AssertEqualText "between-2150-12-31", BetweenText("EUTA+GBLO|2150-06-01", "2150-12-31", "2150-01-01", 1), _
            BetweenOn(Calendar, "2150-12-31", "2150-01-01")
        TEST_Harness.AssertEqualText "add-2026-12-24", AddText("EUTA+GBLO|2150-06-01", "2026-12-24", 1, 1), _
            AddOn(Calendar, "2026-12-24", 1)
    'The first answer again, after every year was built
        TEST_Harness.AssertEqualText "holiday-again", HolidayText("EUTA+GBLO|2150-06-01", "2150-06-01"), _
            HolidayOn(Calendar, "2150-06-01")
    'A literal value for one answer of the shared calendar
        TEST_Harness.AssertEqualText "literal", "2150-06-04", AddOn(Calendar, "2150-05-29", 3)
        Set Calendar = Nothing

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

Private Sub CaseListHelpers()

'
'------------------------------------------------------------------------------
'                        SORT AND SEARCH LISTS OF DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   The sort that keeps the order of equal days, the sort that keeps each day
'   once, and the search. 13 assertions.
'
' WHY THIS EXISTS
'   The joint calendar keeps the first description of a date given twice, so
'   its sort must be stable; its counts search sorted lists
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sorts small lists with repeats, then searches before, at, between and after
'   their days
'
' ERROR POLICY
'   An unexpected error is recorded against the case by
'   TEST_Harness.RecordCaseError and does not stop the run
'
' DEPENDENCIES
'   SerialsText, CORE_BusinessDays, TEST_Harness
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CaseListHelpers"

    Dim Days()          As Long     'A list of days
    Dim Labels()        As String   'Their labels
    Dim Count           As Long     'Days kept

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Record an unexpected error against the case
        On Error GoTo CaseFailed
    'Start the case
        TEST_Harness.BeginCase "list-helpers"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'A stable sort with labels
        ReDim Days(1 To 5)
        ReDim Labels(1 To 5)
        Days(1) = 5
        Labels(1) = "a"
        Days(2) = 3
        Labels(2) = "b"
        Days(3) = 5
        Labels(3) = "c"
        Days(4) = 1
        Labels(4) = "d"
        Days(5) = 3
        Labels(5) = "e"
        CORE_BusinessDays.SortSerials Days, Labels, 5
        TEST_Harness.AssertEqualText "stable-days", "1,3,3,5,5", SerialsText(Days, 5)
        TEST_Harness.AssertEqualText "stable-labels", "d,b,e,a,c", _
            Labels(1) & "," & Labels(2) & "," & Labels(3) & "," & Labels(4) & "," & Labels(5)
    'A sort that keeps each day once, on part of a list
        ReDim Days(1 To 6)
        Days(1) = 9
        Days(2) = 4
        Days(3) = 9
        Days(4) = 2
        Days(5) = 4
        Days(6) = 1
        Count = CORE_BusinessDays.SortUniqueSerials(Days, 5)
        TEST_Harness.AssertEqualDouble "unique-count", 3, Count
        TEST_Harness.AssertEqualText "unique-days", "2,4,9", SerialsText(Days, Count)
    'An empty list and a list of one day
        TEST_Harness.AssertEqualDouble "unique-empty", 0, _
            CORE_BusinessDays.SortUniqueSerials(Days, 0)
        TEST_Harness.AssertEqualDouble "unique-one", 1, CORE_BusinessDays.SortUniqueSerials(Days, 1)
    'The first day not before a serial
        ReDim Days(1 To 3)
        Days(1) = 10
        Days(2) = 20
        Days(3) = 30
        TEST_Harness.AssertEqualDouble "lower-before", 1, CORE_BusinessDays.LowerBound(Days, 3, 5)
        TEST_Harness.AssertEqualDouble "lower-first", 1, CORE_BusinessDays.LowerBound(Days, 3, 10)
        TEST_Harness.AssertEqualDouble "lower-between", 2, CORE_BusinessDays.LowerBound(Days, 3, 15)
        TEST_Harness.AssertEqualDouble "lower-middle", 2, CORE_BusinessDays.LowerBound(Days, 3, 20)
        TEST_Harness.AssertEqualDouble "lower-last", 3, CORE_BusinessDays.LowerBound(Days, 3, 30)
        TEST_Harness.AssertEqualDouble "lower-after", 4, CORE_BusinessDays.LowerBound(Days, 3, 31)
        TEST_Harness.AssertEqualDouble "lower-empty", 1, CORE_BusinessDays.LowerBound(Days, 0, 20)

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

Private Function WeekendText(ByVal Value As Variant) As String

'
'------------------------------------------------------------------------------
'                            READ A WEEKEND AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a weekend argument and writes its closed weekdays.
'
' WHY THIS EXISTS
'   One text compares the seven flags and the condition
'
' INPUTS
'   Value
'     The weekend argument.
'
' RETURNS
'   String
'     Seven characters 0 or 1, Monday first, 1 for a closed day, or "!" and the
'     condition's identifier.
'
' BEHAVIOR
'   Calls TryParseWeekend.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryParseWeekend, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.WeekendText"

    Dim Closed()        As Boolean      'The closed weekdays
    Dim Condition       As KPRCondition 'Condition of the call
    Dim DayIndex        As Long         'Weekday, Monday first
    Dim Text            As String       'The flags written

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The flags, or the condition
        If CORE_BusinessDays.TryParseWeekend(Value, Closed, Condition) Then
            For DayIndex = 1 To 7
                If Closed(DayIndex) Then
                    Text = Text & "1"
                Else
                    Text = Text & "0"
                End If
            Next DayIndex
            WeekendText = Text
        Else
            WeekendText = "!" & CORE_Err.ConditionName(Condition)
        End If

End Function

Private Function ReadPayload( _
    ByRef Payload As Variant, _
    ByVal Calendar As CJointCalendar, _
    ByRef PassedError As Variant, _
    ByRef Condition As KPRCondition) As Boolean
'
'------------------------------------------------------------------------------
'                        READ A PAYLOAD INTO A CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a scalar or a 1-based two-dimensional array as the Calendar argument.
'
' WHY THIS EXISTS
'   The cases pass the payloads that M_Ranges.TryReadArgument returns, without
'   a worksheet
'
' INPUTS
'   Payload
'     A scalar, or an array of at least two elements.
'
'   Calendar
'     A new joint calendar.
'
'   PassedError (ByRef, output)
'     The error passed in, with cdCalendarErrorPropagated.
'
'   Condition (ByRef, output)
'     cdNone, or the failing condition.
'
' RETURNS
'   Boolean
'     As TryReadCalendar.
'
' BEHAVIOR
'   Describes an array by its bounds and a scalar as one cell, then calls
'   TryReadCalendar.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryReadCalendar
'
' NOTES
'   The 1 by 1 array of a single cell is unwrapped by M_Ranges before the core
'   reads it
'
' UPDATED
'   2026-12-17
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.ReadPayload"

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'An array by its bounds, a scalar as one cell
        If VBA.IsArray(Payload) Then
            ReadPayload = CORE_BusinessDays.TryReadCalendar(Payload, skArray, UBound(Payload, 1), _
                UBound(Payload, 2), Calendar, PassedError, Condition)
        Else
            ReadPayload = CORE_BusinessDays.TryReadCalendar(Payload, skScalar, 1, 1, Calendar, _
                PassedError, Condition)
        End If

End Function

Private Function ReadOutcome(ByVal Payload As Variant) As String

'
'------------------------------------------------------------------------------
'                    READ A CALENDAR AND REPORT THE OUTCOME
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a payload into a new calendar and reports the outcome.
'
' WHY THIS EXISTS
'   The reading case asks only for the outcome
'
' INPUTS
'   Payload
'     A scalar, or an array of at least two elements.
'
' RETURNS
'   String
'     ok, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls ReadPayload on a new calendar.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   ReadPayload, CJointCalendar, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.ReadOutcome"

    Dim Calendar        As CJointCalendar   'The calendar read
    Dim PassedError     As Variant          'An error passed in
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'ok, or the condition
        Set Calendar = New CJointCalendar
        If ReadPayload(Payload, Calendar, PassedError, Condition) Then
            ReadOutcome = "ok"
        Else
            ReadOutcome = "!" & CORE_Err.ConditionName(Condition)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function PassedText(ByVal Payload As Variant) As String

'
'------------------------------------------------------------------------------
'                    REPORT THE ERROR A CALENDAR PASSES ON
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a payload that holds an Excel error and writes the error passed on.
'
' WHY THIS EXISTS
'   An error in the Calendar argument is returned unchanged for the whole call
'
' INPUTS
'   Payload
'     A scalar, or an array of at least two elements.
'
' RETURNS
'   String
'     The error as VBA writes it, such as Error 2042, or "!" and the
'     condition's identifier when no error was passed on, or ok.
'
' BEHAVIOR
'   Calls ReadPayload on a new calendar.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   ReadPayload, CJointCalendar, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.PassedText"

    Dim Calendar        As CJointCalendar   'The calendar read
    Dim PassedError     As Variant          'An error passed in
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The error passed on, or the outcome
        Set Calendar = New CJointCalendar
        If ReadPayload(Payload, Calendar, PassedError, Condition) Then
            PassedText = "ok"
        ElseIf Condition = cdCalendarErrorPropagated Then
            PassedText = VBA.CStr(PassedError)
        Else
            PassedText = "!" & CORE_Err.ConditionName(Condition)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function ColumnOf(ParamArray Values() As Variant) As Variant

'
'------------------------------------------------------------------------------
'                            BUILD A COLUMN PAYLOAD
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a 1-based column of the values given.
'
' WHY THIS EXISTS
'   A column is the payload of a one-column Range
'
' INPUTS
'   Values
'     The values, from the top.
'
' RETURNS
'   Variant
'     A two-dimensional array of one column.
'
' BEHAVIOR
'   Copies each value into its row.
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.ColumnOf"

    Dim Result()        As Variant  'The column
    Dim Count           As Long     'Values given
    Dim RowIndex        As Long     'Row filled

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'One value per row
        Count = UBound(Values) - LBound(Values) + 1
        ReDim Result(1 To Count, 1 To 1)
        For RowIndex = 1 To Count
            Result(RowIndex, 1) = Values(LBound(Values) + RowIndex - 1)
        Next RowIndex
        ColumnOf = Result

End Function

Private Function TableOf( _
    ByVal ColumnCount As Long, _
    ParamArray Values() As Variant) As Variant
'
'------------------------------------------------------------------------------
'                            BUILD A TABLE PAYLOAD
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a 1-based table of the values given, row by row.
'
' WHY THIS EXISTS
'   A table is the payload of a Range of two or more columns
'
' INPUTS
'   ColumnCount
'     The number of columns.
'
'   Values
'     The values, row by row; a multiple of ColumnCount.
'
' RETURNS
'   Variant
'     A two-dimensional array.
'
' BEHAVIOR
'   Copies each value into its row and column.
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.TableOf"

    Dim Result()        As Variant  'The table
    Dim RowCount        As Long     'Rows of the table
    Dim RowIndex        As Long     'Row filled
    Dim ColIndex        As Long     'Column filled

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The values row by row
        RowCount = (UBound(Values) - LBound(Values) + 1) \ ColumnCount
        ReDim Result(1 To RowCount, 1 To ColumnCount)
        For RowIndex = 1 To RowCount
            For ColIndex = 1 To ColumnCount
                Result(RowIndex, ColIndex) = Values(LBound(Values) + (RowIndex - 1) * ColumnCount + ColIndex - 1)
            Next ColIndex
        Next RowIndex
        TableOf = Result

End Function

Private Function BuildCalendar( _
    ByVal Spec As String, _
    ByVal Weekend As Variant, _
    ByVal Calendar As CJointCalendar) As String
'
'------------------------------------------------------------------------------
'                          BUILD A CALENDAR FROM TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a calendar written as rows joined by a bar, and sets its weekend.
'
' WHY THIS EXISTS
'   The cases name a joint calendar in one text, as
'   tests/derivations/business_day_reference.py reads it
'
' INPUTS
'   Spec
'     The rows joined by |, such as EUTA+USNY|2026-12-28; a row may carry a
'     second column after =, such as 2026-12-24=Office closed.
'
'   Weekend
'     The weekend argument.
'
'   Calendar
'     A new joint calendar.
'
' RETURNS
'   String
'     An empty string on success, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Reads one row without = as a scalar, several as a column, and rows with
'   = as two columns, a blank second column where a row has none or nothing
'   after =; then reads the weekend.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   ReadPayload, CORE_BusinessDays.TryParseWeekend, CJointCalendar.SetWeekend,
'   CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.BuildCalendar"

    Dim Parts()         As String       'The rows of the text
    Dim Column()        As Variant      'Several rows as a column
    Dim Columns         As Long         'One column, or two with descriptions
    Dim Fields()        As String       'A row split at =
    Dim Payload         As Variant      'The payload read
    Dim RowIndex        As Long         'Row copied
    Dim PassedError     As Variant      'An error passed in
    Dim Closed()        As Boolean      'The closed weekdays
    Dim Condition       As KPRCondition 'Condition of the call

'------------------------------------------------------------------------------
' BUILD PAYLOAD
'------------------------------------------------------------------------------
    'A description makes two columns
        Parts = VBA.Split(Spec, "|")
        Columns = 1
        If VBA.InStr(1, Spec, "=", vbBinaryCompare) > 0 Then Columns = 2
    'One row without a description is a scalar, any other text a table
        If UBound(Parts) = LBound(Parts) And Columns = 1 Then
            Payload = Parts(LBound(Parts))
        Else
            ReDim Column(1 To UBound(Parts) - LBound(Parts) + 1, 1 To Columns)
            For RowIndex = 1 To UBound(Parts) - LBound(Parts) + 1
                Fields = VBA.Split(Parts(LBound(Parts) + RowIndex - 1), "=", 2)
                Column(RowIndex, 1) = Fields(0)
                If Columns = 2 Then
                    Column(RowIndex, 2) = Empty
                    If UBound(Fields) = 1 Then
                        If VBA.Len(Fields(1)) > 0 Then Column(RowIndex, 2) = Fields(1)
                    End If
                End If
            Next RowIndex
            Payload = Column
        End If

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'Read the calendar, then the weekend
        BuildCalendar = vbNullString
        If Not ReadPayload(Payload, Calendar, PassedError, Condition) Then
            BuildCalendar = "!" & CORE_Err.ConditionName(Condition)
        ElseIf Not CORE_BusinessDays.TryParseWeekend(Weekend, Closed, Condition) Then
            BuildCalendar = "!" & CORE_Err.ConditionName(Condition)
        Else
            Calendar.SetWeekend Closed
        End If

End Function

Private Function DateOf(ByVal Iso As String) As Date

'
'------------------------------------------------------------------------------
'                               READ AN ISO DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the date that ISO text names.
'
' WHY THIS EXISTS
'   The cases write dates as text, as the reference does
'
' INPUTS
'   Iso
'     YYYY-MM-DD, a date inside the window.
'
' RETURNS
'   Date
'     The date.
'
' BEHAVIOR
'   Builds the date from its year, month and day.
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.DateOf"

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The date of the three parts
        DateOf = VBA.DateSerial(VBA.CInt(VBA.Left$(Iso, 4)), VBA.CInt(VBA.Mid$(Iso, 6, 2)), _
            VBA.CInt(VBA.Right$(Iso, 2)))

End Function

Private Function IsoOf(ByVal DateIn As Date) As String

'
'------------------------------------------------------------------------------
'                           WRITE A DATE AS ISO TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a date as YYYY-MM-DD.
'
' WHY THIS EXISTS
'   The cases compare dates as text, as the reference writes them
'
' INPUTS
'   DateIn
'     A date inside the window.
'
' RETURNS
'   String
'     YYYY-MM-DD.
'
' BEHAVIOR
'   Pads the year, the month and the day with zeros.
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.IsoOf"

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The three parts, padded
        IsoOf = VBA.Right$("000" & VBA.CStr(VBA.Year(DateIn)), 4) & "-" & _
            VBA.Right$("0" & VBA.CStr(VBA.Month(DateIn)), 2) & "-" & _
            VBA.Right$("0" & VBA.CStr(VBA.Day(DateIn)), 2)

End Function

Private Function HolidayOn( _
    ByVal Calendar As CJointCalendar, _
    ByVal Iso As String) As String
'
'------------------------------------------------------------------------------
'                         TEST A HOLIDAY ON A CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a date is a holiday of a calendar.
'
' WHY THIS EXISTS
'   The reuse case asks one calendar many questions; the other cases build a
'   calendar for each
'
' INPUTS
'   Calendar
'     A joint calendar, read.
'
'   Iso
'     The date, YYYY-MM-DD.
'
' RETURNS
'   String
'     TRUE, FALSE, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryIsHoliday.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryIsHoliday, DateOf, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.HolidayOn"

    Dim Result          As Boolean      'The answer
    Dim Condition       As KPRCondition 'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'TRUE, FALSE, or the condition
        If Not CORE_BusinessDays.TryIsHoliday(Calendar, DateOf(Iso), Result, Condition) Then
            HolidayOn = "!" & CORE_Err.ConditionName(Condition)
        ElseIf Result Then
            HolidayOn = "TRUE"
        Else
            HolidayOn = "FALSE"
        End If

End Function

Private Function BusinessOn( _
    ByVal Calendar As CJointCalendar, _
    ByVal Iso As String) As String
'
'------------------------------------------------------------------------------
'                      TEST A BUSINESS DAY ON A CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a date is a business day of a calendar.
'
' WHY THIS EXISTS
'   The reuse case asks one calendar many questions; the other cases build a
'   calendar for each
'
' INPUTS
'   Calendar
'     A joint calendar, read, with its weekend.
'
'   Iso
'     The date, YYYY-MM-DD.
'
' RETURNS
'   String
'     TRUE, FALSE, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryIsBusinessDay.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryIsBusinessDay, DateOf, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.BusinessOn"

    Dim Result          As Boolean      'The answer
    Dim Condition       As KPRCondition 'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'TRUE, FALSE, or the condition
        If Not CORE_BusinessDays.TryIsBusinessDay(Calendar, DateOf(Iso), Result, Condition) Then
            BusinessOn = "!" & CORE_Err.ConditionName(Condition)
        ElseIf Result Then
            BusinessOn = "TRUE"
        Else
            BusinessOn = "FALSE"
        End If

End Function

Private Function AddOn( _
    ByVal Calendar As CJointCalendar, _
    ByVal Iso As String, _
    ByVal Shift As Long) As String
'
'------------------------------------------------------------------------------
'                          SHIFT A DATE ON A CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Shifts a date by business days of a calendar.
'
' WHY THIS EXISTS
'   The reuse case asks one calendar many questions; the other cases build a
'   calendar for each
'
' INPUTS
'   Calendar
'     A joint calendar, read, with its weekend.
'
'   Iso
'     The date, YYYY-MM-DD.
'
'   Shift
'     The business days to move, negative for earlier.
'
' RETURNS
'   String
'     The shifted date, YYYY-MM-DD, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryAddBusinessDays.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryAddBusinessDays, DateOf, IsoOf, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.AddOn"

    Dim Result          As Date         'The shifted date
    Dim Condition       As KPRCondition 'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The shifted date, or the condition
        If CORE_BusinessDays.TryAddBusinessDays(Calendar, DateOf(Iso), Shift, Result, Condition) Then
            AddOn = IsoOf(Result)
        Else
            AddOn = "!" & CORE_Err.ConditionName(Condition)
        End If

End Function

Private Function BetweenOn( _
    ByVal Calendar As CJointCalendar, _
    ByVal StartIso As String, _
    ByVal EndIso As String) As String
'
'------------------------------------------------------------------------------
'                      COUNT BUSINESS DAYS ON A CALENDAR
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the business days of a calendar between two dates.
'
' WHY THIS EXISTS
'   The reuse case asks one calendar many questions; the other cases build a
'   calendar for each
'
' INPUTS
'   Calendar
'     A joint calendar, read, with its weekend.
'
'   StartIso
'     The start, YYYY-MM-DD.
'
'   EndIso
'     The end, YYYY-MM-DD.
'
' RETURNS
'   String
'     The signed count, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryBusinessDaysBetween.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryBusinessDaysBetween, DateOf, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.BetweenOn"

    Dim Result          As Long         'The count
    Dim Condition       As KPRCondition 'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The count, or the condition
        If CORE_BusinessDays.TryBusinessDaysBetween(Calendar, DateOf(StartIso), DateOf(EndIso), _
            Result, Condition) Then
            BetweenOn = VBA.CStr(Result)
        Else
            BetweenOn = "!" & CORE_Err.ConditionName(Condition)
        End If

End Function

Private Function HolidayText( _
    ByVal Spec As String, _
    ByVal Iso As String) As String
'
'------------------------------------------------------------------------------
'                                TEST A HOLIDAY
'------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a date is a holiday of a calendar written as text.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes every literal call of it
'   with the reference
'
' INPUTS
'   Spec
'     The calendar, as BuildCalendar reads it.
'
'   Iso
'     The date, YYYY-MM-DD.
'
' RETURNS
'   String
'     As HolidayOn, or the condition of reading the calendar.
'
' BEHAVIOR
'   Builds a new calendar, then asks it.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   BuildCalendar, HolidayOn, CJointCalendar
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.HolidayText"

    Dim Calendar        As CJointCalendar   'The calendar asked
    Dim Outcome         As String           'Outcome of reading it

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The answer, or the condition of reading the calendar
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar(Spec, 1, Calendar)
        If VBA.Len(Outcome) > 0 Then
            HolidayText = Outcome
        Else
            HolidayText = HolidayOn(Calendar, Iso)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function BusinessText( _
    ByVal Spec As String, _
    ByVal Iso As String, _
    ByVal Weekend As Variant) As String
'
'------------------------------------------------------------------------------
'                             TEST A BUSINESS DAY
'------------------------------------------------------------------------------
' PURPOSE
'   Tests whether a date is a business day of a calendar written as text.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes every literal call of it
'   with the reference
'
' INPUTS
'   Spec
'     The calendar, as BuildCalendar reads it.
'
'   Iso
'     The date, YYYY-MM-DD.
'
'   Weekend
'     The weekend argument.
'
' RETURNS
'   String
'     As BusinessOn, or the condition of reading the calendar.
'
' BEHAVIOR
'   Builds a new calendar, then asks it.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   BuildCalendar, BusinessOn, CJointCalendar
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.BusinessText"

    Dim Calendar        As CJointCalendar   'The calendar asked
    Dim Outcome         As String           'Outcome of reading it

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The answer, or the condition of reading the calendar
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar(Spec, Weekend, Calendar)
        If VBA.Len(Outcome) > 0 Then
            BusinessText = Outcome
        Else
            BusinessText = BusinessOn(Calendar, Iso)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function AddText( _
    ByVal Spec As String, _
    ByVal Iso As String, _
    ByVal Shift As Long, _
    ByVal Weekend As Variant) As String
'
'------------------------------------------------------------------------------
'                                 SHIFT A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Shifts a date by business days of a calendar written as text.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes every literal call of it
'   with the reference
'
' INPUTS
'   Spec
'     The calendar, as BuildCalendar reads it.
'
'   Iso
'     The date, YYYY-MM-DD.
'
'   Shift
'     The business days to move, negative for earlier.
'
'   Weekend
'     The weekend argument.
'
' RETURNS
'   String
'     As AddOn, or the condition of reading the calendar.
'
' BEHAVIOR
'   Builds a new calendar, then asks it.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   BuildCalendar, AddOn, CJointCalendar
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.AddText"

    Dim Calendar        As CJointCalendar   'The calendar asked
    Dim Outcome         As String           'Outcome of reading it

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The answer, or the condition of reading the calendar
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar(Spec, Weekend, Calendar)
        If VBA.Len(Outcome) > 0 Then
            AddText = Outcome
        Else
            AddText = AddOn(Calendar, Iso, Shift)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function BetweenText( _
    ByVal Spec As String, _
    ByVal StartIso As String, _
    ByVal EndIso As String, _
    ByVal Weekend As Variant) As String
'
'------------------------------------------------------------------------------
'                             COUNT BUSINESS DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the business days of a calendar written as text between two dates.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes every literal call of it
'   with the reference
'
' INPUTS
'   Spec
'     The calendar, as BuildCalendar reads it.
'
'   StartIso
'     The start, YYYY-MM-DD.
'
'   EndIso
'     The end, YYYY-MM-DD.
'
'   Weekend
'     The weekend argument.
'
' RETURNS
'   String
'     As BetweenOn, or the condition of reading the calendar.
'
' BEHAVIOR
'   Builds a new calendar, then asks it.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   BuildCalendar, BetweenOn, CJointCalendar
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.BetweenText"

    Dim Calendar        As CJointCalendar   'The calendar asked
    Dim Outcome         As String           'Outcome of reading it

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The answer, or the condition of reading the calendar
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar(Spec, Weekend, Calendar)
        If VBA.Len(Outcome) > 0 Then
            BetweenText = Outcome
        Else
            BetweenText = BetweenOn(Calendar, StartIso, EndIso)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function ConventionText(ByVal Value As Variant) As String

'
'------------------------------------------------------------------------------
'                          READ A CONVENTION ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a convention argument and names the convention read.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes every literal call of it
'   with the reference
'
' INPUTS
'   Value
'     The argument's single element.
'
' RETURNS
'   String
'     The convention's token, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Calls TryParseConvention, then names the convention by its token.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryParseConvention, CORE_Err.ConditionName
'
' NOTES
'   None
'
' UPDATED
'   2026-12-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.ConventionText"

    Dim Convention      As KPRRollConvention    'The convention read
    Dim Condition       As KPRCondition         'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The condition of a value that names no convention
        If Not CORE_BusinessDays.TryParseConvention(Value, Convention, Condition) Then
            ConventionText = "!" & CORE_Err.ConditionName(Condition)
            Exit Function
        End If
    'The token of the convention read
        Select Case Convention
            Case rcFollowing
                ConventionText = "FOLLOWING"
            Case rcModFollowing
                ConventionText = "MODFOLLOWING"
            Case rcPreceding
                ConventionText = "PRECEDING"
            Case rcModPreceding
                ConventionText = "MODPRECEDING"
            Case rcNone
                ConventionText = "NONE"
            Case Else
                ConventionText = "?"
        End Select

End Function

Private Function RollText( _
    ByVal Spec As String, _
    ByVal Iso As String, _
    ByVal ConventionIn As String, _
    ByVal Weekend As Variant) As String
'
'------------------------------------------------------------------------------
'                                 ROLL A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Rolls a date by a convention on a calendar written as text.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes every literal call of it
'   with the reference
'
' INPUTS
'   Spec
'     The calendar, as BuildCalendar reads it.
'
'   Iso
'     The date, YYYY-MM-DD.
'
'   ConventionIn
'     The convention argument, as text.
'
'   Weekend
'     The weekend argument.
'
' RETURNS
'   String
'     The rolled date, YYYY-MM-DD, or "!" and the condition's identifier of
'     reading the convention, reading the calendar or rolling.
'
' BEHAVIOR
'   Reads the convention, builds a new calendar, then rolls the date.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   CORE_BusinessDays.TryParseConvention, CORE_BusinessDays.TryRollDate,
'   BuildCalendar, DateOf, IsoOf, CORE_Err.ConditionName, CJointCalendar
'
' NOTES
'   None
'
' UPDATED
'   2026-12-21
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.RollText"

    Dim Calendar        As CJointCalendar       'The calendar asked
    Dim Convention      As KPRRollConvention    'The convention read
    Dim Condition       As KPRCondition         'Condition of a call
    Dim Outcome         As String               'Outcome of reading the calendar
    Dim Result          As Date                 'The rolled date

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The condition of a convention that is not read
        If Not CORE_BusinessDays.TryParseConvention(ConventionIn, Convention, Condition) Then
            RollText = "!" & CORE_Err.ConditionName(Condition)
            Exit Function
        End If
    'The rolled date, or the condition of reading the calendar or rolling
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar(Spec, Weekend, Calendar)
        If VBA.Len(Outcome) > 0 Then
            RollText = Outcome
        ElseIf CORE_BusinessDays.TryRollDate(Calendar, DateOf(Iso), Convention, Result, Condition) Then
            RollText = IsoOf(Result)
        Else
            RollText = "!" & CORE_Err.ConditionName(Condition)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function NameText( _
    ByVal Spec As String, _
    ByVal Iso As String) As String
'
'------------------------------------------------------------------------------
'                    NAME THE HOLIDAY OF A CALENDAR IN TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the holiday name of a date under a calendar written as text, or
'   the condition.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes each literal call with
'   business_day_reference.holiday_name
'
' INPUTS
'   Spec
'     The calendar's rows joined by |; a user holiday may carry its
'     description after =.
'
'   Iso
'     The date, in ISO form.
'
' RETURNS
'   String
'     The name, empty text, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Builds the calendar, then calls CORE_BusinessDays.TryHolidayName.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   BuildCalendar, DateOf, CORE_BusinessDays.TryHolidayName,
'   CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.NameText"

    Dim Calendar        As CJointCalendar   'The calendar asked
    Dim Outcome         As String           'Outcome of reading it
    Dim Result          As String           'The name
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The name, or the condition of reading the calendar or of the call
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar(Spec, 1, Calendar)
        If VBA.Len(Outcome) > 0 Then
            NameText = Outcome
        ElseIf CORE_BusinessDays.TryHolidayName(Calendar, DateOf(Iso), Result, Condition) Then
            NameText = Result
        Else
            NameText = "!" & CORE_Err.ConditionName(Condition)
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the calendar
        Set Calendar = Nothing
        Exit Function

End Function

Private Function ListText( _
    ByVal Spec As String, _
    ByVal StartIso As String, _
    ByVal EndIso As String) As String
'
'------------------------------------------------------------------------------
'                   LIST THE HOLIDAYS OF A CALENDAR IN TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the holidays of a calendar written as text between two dates,
'   each as its ISO date, = and its name, joined by |; or the condition.
'
' WHY THIS EXISTS
'   tests/test_business_day_reference.py recomputes each literal call with
'   business_day_reference.holidays
'
' INPUTS
'   Spec
'     The calendar's rows joined by |; a user holiday may carry its
'     description after =.
'
'   StartIso
'     The first day, in ISO form.
'
'   EndIso
'     The last day, in ISO form.
'
' RETURNS
'   String
'     The rows, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Builds the calendar, then calls CORE_BusinessDays.TryListHolidays and
'   checks that the count matches the arrays it returns.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   BuildCalendar, DateOf, IsoOf, CORE_BusinessDays.TryListHolidays,
'   CORE_Err.ConditionName
'
' NOTES
'   A count that disagrees with the arrays reads as a text no reference
'   gives, so the assertion fails
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.ListText"

    Dim Calendar        As CJointCalendar   'The calendar asked
    Dim Outcome         As String           'Outcome of reading it
    Dim Dates()         As Date             'The holidays
    Dim NameList()      As String           'Their names
    Dim Count           As Long             'Holidays listed
    Dim Condition       As KPRCondition     'Condition of the call
    Dim RowIndex        As Long             'Row written
    Dim Rows()          As String           'Each row as text

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The condition of reading the calendar or of the call
        Set Calendar = New CJointCalendar
        Outcome = BuildCalendar(Spec, 1, Calendar)
        If VBA.Len(Outcome) > 0 Then
            ListText = Outcome
        ElseIf Not CORE_BusinessDays.TryListHolidays(Calendar, DateOf(StartIso), DateOf(EndIso), _
            Dates, NameList, Count, Condition) Then
            ListText = "!" & CORE_Err.ConditionName(Condition)
    'The rows, when the count matches the arrays
        ElseIf UBound(Dates) <> Count Or UBound(NameList) <> Count Then
            ListText = "COUNT " & Count & " OF " & UBound(Dates)
        Else
            ReDim Rows(1 To Count)
            For RowIndex = 1 To Count
                Rows(RowIndex) = IsoOf(Dates(RowIndex)) & "=" & NameList(RowIndex)
            Next RowIndex
            ListText = VBA.Join(Rows, "|")
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the calendar
        Set Calendar = Nothing
        Exit Function

End Function

Private Function CapacityText(ByVal RowCount As Long) As String

'
'------------------------------------------------------------------------------
'                  LIST A USER LIST OF MANY CONSECUTIVE DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Lists a user holiday list of consecutive days from the first day of the
'   window, and returns the count listed or the condition.
'
' WHY THIS EXISTS
'   CALC-16, failure behaviour: a list of more than 50,000 rows is
'   CAPACITY_EXCEEDED, since two columns make more elements than the common
'   cap
'
' INPUTS
'   RowCount
'     The number of user holidays.
'
' RETURNS
'   String
'     The count, or "!" and the condition's identifier.
'
' BEHAVIOR
'   Reads a column of serials from 1900-03-01 into a calendar, then lists the
'   whole window.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   ReadPayload, DateOf, CORE_BusinessDays.TryListHolidays,
'   CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.CapacityText"

    Dim Column()        As Variant          'The user holidays, as serials
    Dim Payload         As Variant          'The column, as a payload
    Dim RowIndex        As Long             'Row written
    Dim FirstSerial     As Long             'The window's first day, as a serial
    Dim Calendar        As CJointCalendar   'The calendar read
    Dim PassedError     As Variant          'An error passed in
    Dim Dates()         As Date             'The holidays
    Dim NameList()      As String           'Their names
    Dim Count           As Long             'Holidays listed
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' BUILD PAYLOAD
'------------------------------------------------------------------------------
    'Consecutive days from the first day of the window
        FirstSerial = VBA.CLng(DateOf("1900-03-01"))
        ReDim Column(1 To RowCount, 1 To 1)
        For RowIndex = 1 To RowCount
            Column(RowIndex, 1) = FirstSerial + RowIndex - 1
        Next RowIndex
        Payload = Column

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The count, or the condition
        Set Calendar = New CJointCalendar
        If Not ReadPayload(Payload, Calendar, PassedError, Condition) Then
            CapacityText = "!" & CORE_Err.ConditionName(Condition)
        ElseIf CORE_BusinessDays.TryListHolidays(Calendar, DateOf("1900-03-01"), _
            DateOf("9999-12-31"), Dates, NameList, Count, Condition) Then
            CapacityText = VBA.CStr(Count)
        Else
            CapacityText = "!" & CORE_Err.ConditionName(Condition)
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the calendar
        Set Calendar = Nothing
        Exit Function

End Function

Private Function MatchText(ByVal Code As String) As String

'
'------------------------------------------------------------------------------
'               COMPARE A CALENDAR'S HOLIDAY LIST WITH ITS CORE
'------------------------------------------------------------------------------
' PURPOSE
'   Compares, for every covered year, the holiday list of a built-in
'   calendar with the closed days and names of CORE_Calendars.
'
' WHY THIS EXISTS
'   #93: the closed-day list must match the core for every built-in
'   calendar
'
' INPUTS
'   Code
'     A built-in code.
'
' RETURNS
'   String
'     MATCH, or the first year and row that differ.
'
' BEHAVIOR
'   Builds the calendar, then compares each year from the first to the last
'   of the coverage with YearText, and stops at the first difference.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   BuildCalendar, YearText, CORE_Calendars (the coverage years)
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.MatchText"

    Dim Calendar        As CJointCalendar   'The calendar asked
    Dim YearIn          As Long             'Year compared
    Dim Difference      As String           'The first difference of a year

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The calendar alone, with the default weekend
        Set Calendar = New CJointCalendar
        MatchText = BuildCalendar(Code, 1, Calendar)
    'Each covered year, until the first difference
        If VBA.Len(MatchText) = 0 Then
            MatchText = "MATCH"
            For YearIn = CORE_Calendars.COVERAGE_FIRST_YEAR To CORE_Calendars.COVERAGE_LAST_YEAR
                Difference = YearText(Calendar, Code, YearIn)
                If VBA.Len(Difference) > 0 Then
                    MatchText = Difference
                    Exit For
                End If
            Next YearIn
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Release the calendar
        Set Calendar = Nothing
        Exit Function

End Function

Private Function YearText( _
    ByVal Calendar As CJointCalendar, _
    ByVal Code As String, _
    ByVal YearIn As Long) As String
'
'------------------------------------------------------------------------------
'                COMPARE ONE YEAR'S HOLIDAY LIST WITH ITS CORE
'------------------------------------------------------------------------------
' PURPOSE
'   Compares the holiday list of one year of a built-in calendar with the
'   closed days and names of CORE_Calendars.
'
' WHY THIS EXISTS
'   MatchText compares every covered year this way
'
' INPUTS
'   Calendar
'     The joint calendar of the code alone.
'
'   Code
'     The built-in code.
'
'   YearIn
'     A covered year.
'
' RETURNS
'   String
'     An empty string when every row matches, else the year and the first
'     difference.
'
' BEHAVIOR
'   Lists the year through CORE_BusinessDays.TryListHolidays, then compares
'   the count, each date and each name with CORE_Calendars.TryClosedDays.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   IsoOf, CORE_BusinessDays.TryListHolidays, CORE_Calendars.TryClosedDays
'
' NOTES
'   A year that the list refuses counts as one of no row
'
' UPDATED
'   2026-12-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.YearText"

    Dim Dates()         As Date             'The holidays listed
    Dim NameList()      As String           'Their names
    Dim Count           As Long             'Holidays listed
    Dim Condition       As KPRCondition     'Condition of a call
    Dim CoreDates()     As Date             'The core's closed days
    Dim CoreNames()     As String           'Their names
    Dim CoreCount       As Long             'The core's closed days counted
    Dim RowIndex        As Long             'Row compared

'------------------------------------------------------------------------------
' COMPARE LISTS
'------------------------------------------------------------------------------
    'The list of the year, and the core's closed days
        YearText = vbNullString
        If Not CORE_BusinessDays.TryListHolidays(Calendar, VBA.DateSerial(YearIn, 1, 1), _
            VBA.DateSerial(YearIn, 12, 31), Dates, NameList, Count, Condition) Then Count = 0
        If Not CORE_Calendars.TryClosedDays(Code, YearIn, CoreDates, CoreNames, CoreCount, _
            Condition) Then
            YearText = YearIn & ": core refused"
            Exit Function
        End If
    'The same number of rows, then the same date and name in each
        If Count <> CoreCount Then
            YearText = YearIn & ": " & Count & " rows, core " & CoreCount
            Exit Function
        End If
        For RowIndex = 1 To Count
            If Dates(RowIndex) <> CoreDates(RowIndex) Or _
                VBA.StrComp(NameList(RowIndex), CoreNames(RowIndex), vbBinaryCompare) <> 0 Then
                YearText = YearIn & ": row " & RowIndex & " " & IsoOf(Dates(RowIndex))
                Exit Function
            End If
        Next RowIndex

End Function

Private Function LabelText( _
    ByVal Payload As Variant, _
    ByVal Iso As String) As String
'
'------------------------------------------------------------------------------
'                            LOOK UP A DESCRIPTION
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a payload into a new calendar and returns the description of a date.
'
' WHY THIS EXISTS
'   The descriptions case compares the description each date keeps
'
' INPUTS
'   Payload
'     A scalar, or an array of at least two elements.
'
'   Iso
'     The date, YYYY-MM-DD.
'
' RETURNS
'   String
'     The description, an empty string for none, or "!" and the condition's
'     identifier.
'
' BEHAVIOR
'   Calls ReadPayload, then HolidayLabel.
'
' ERROR POLICY
'   None: an error reaches the case's handler
'
' DEPENDENCIES
'   ReadPayload, CJointCalendar.HolidayLabel, DateOf, CORE_Err.ConditionName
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.LabelText"

    Dim Calendar        As CJointCalendar   'The calendar read
    Dim PassedError     As Variant          'An error passed in
    Dim Condition       As KPRCondition     'Condition of the call

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The description, or the condition
        Set Calendar = New CJointCalendar
        If ReadPayload(Payload, Calendar, PassedError, Condition) Then
            LabelText = Calendar.HolidayLabel(DateOf(Iso))
        Else
            LabelText = "!" & CORE_Err.ConditionName(Condition)
        End If
    'Release the calendar
        Set Calendar = Nothing

End Function

Private Function SerialsText( _
    ByRef Days() As Long, _
    ByVal Count As Long) As String
'
'------------------------------------------------------------------------------
'                             WRITE A LIST OF DAYS
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the first days of a list, separated by commas.
'
' WHY THIS EXISTS
'   One text compares a whole sorted list
'
' INPUTS
'   Days
'     The list, from 1.
'
'   Count
'     The days to write.
'
' RETURNS
'   String
'     The days, such as 1,3,5; empty for none.
'
' BEHAVIOR
'   Joins the days.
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
    Const PROC_NAME     As String = "TEST_CoreBusinessDays.SerialsText"

    Dim DayIndex        As Long     'Day written
    Dim Text            As String   'The list written

'------------------------------------------------------------------------------
' ASSIGN RESULT
'------------------------------------------------------------------------------
    'The days, separated by commas
        For DayIndex = 1 To Count
            If DayIndex > 1 Then Text = Text & ","
            Text = Text & VBA.CStr(Days(DayIndex))
        Next DayIndex
        SerialsText = Text

End Function
