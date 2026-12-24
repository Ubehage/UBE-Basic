Attribute VB_Name = "Dates"
'VB6's dates (VBA.DateTime), as UBE library code. A Date is a Double: the days since 1899-12-30, its fraction
'the time of day (before 1899-12-30 the time is taken away: -1.25 is 1899-12-29 06:00:00). As text a Date is
'written and read as ISO, the same on every PC (owner, 2026-12-11; VB6 uses the regional settings): the compiler
'calls StringFromDate and StringToDate. The Public functions are VB6's, measured with VB6 (2026-12-11).
Option Explicit

'The intervals of DateAdd, DateDiff and DatePart (DateIntervalKind).
Private Const DATE_YEAR As Long = 1
Private Const DATE_QUARTER As Long = 2
Private Const DATE_MONTH As Long = 3
Private Const DATE_DAYOFYEAR As Long = 4
Private Const DATE_DAY As Long = 5
Private Const DATE_WEEKDAY As Long = 6
Private Const DATE_WEEK As Long = 7
Private Const DATE_HOUR As Long = 8
Private Const DATE_MINUTE As Long = 9
Private Const DATE_SECOND As Long = 10

'Returns the year of a Date (VB6: Year): its time rounded to whole seconds first, as all parts of a Date are
'(DateParts), so 2026-12-31 23:59:59.6 is in 2027.
Public Function Year(ByVal D As Date) As Integer
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long

  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
  Year = CalendarYear
End Function

'Returns the month of a Date, 1 to 12 (VB6: Month).
Public Function Month(ByVal D As Date) As Integer
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long

  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
  Month = CalendarMonth
End Function

'Returns the day of the month of a Date, 1 to 31 (VB6: Day).
Public Function Day(ByVal D As Date) As Integer
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long

  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
  Day = CalendarDay
End Function

'Returns the hour of a Date's time, 0 to 23 (VB6: Hour).
Public Function Hour(ByVal D As Date) As Integer
  Dim Days As Long
  Dim Seconds As Long

  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  Hour = (Seconds \ 3600)
End Function

'Returns the minute of a Date's time, 0 to 59 (VB6: Minute).
Public Function Minute(ByVal D As Date) As Integer
  Dim Days As Long
  Dim Seconds As Long

  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  Minute = ((Seconds \ 60) Mod 60)
End Function

'Returns the second of a Date's time, 0 to 59 (VB6: Second).
Public Function Second(ByVal D As Date) As Integer
  Dim Days As Long
  Dim Seconds As Long

  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  Second = (Seconds Mod 60)
End Function

'Returns the day of the week of a Date, 1 to 7, 1 being FirstDayOfWeek (VB6: Weekday): vbSunday (1, without
'it) to vbSaturday (7), or vbUseSystemDayOfWeek (0) for the PC's first day of the week; another is error 5.
Public Function Weekday(ByVal D As Date, Optional ByVal FirstDayOfWeek As Long = 1) As Integer
  Dim Days As Long
  Dim Seconds As Long

  If (FirstDayOfWeek = 0) Then FirstDayOfWeek = PlatformFirstDayOfWeek()
  If (FirstDayOfWeek = 0) Then Err.Raise 7
  If ((FirstDayOfWeek < 1) Or (FirstDayOfWeek > 7)) Then Err.Raise 5
  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  Weekday = DateWeekday(Days, FirstDayOfWeek)
End Function

'Returns the Date of a day (VB6: DateSerial): months over 12 or below 1 are counted into the year first, then
'DayValue - 1 days are added to the first of that month (DateSerial(2026, 13, 0) is 2026-12-31). The year is taken
'as written (owner, 2026-12-11; VB6 reads 0 to 99 by a setting of the PC): a year below 100 or above 9999 after
'the months, or a day outside the dates, is error 5.
Public Function DateSerial(ByVal YearValue As Integer, ByVal MonthValue As Integer, ByVal DayValue As Integer) As Date
  Dim Months As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim Days As Long

  Months = ((YearValue * 12) + (MonthValue - 1))
  CalendarYear = (Months \ 12)
  If ((Months Mod 12) < 0) Then CalendarYear = (CalendarYear - 1)
  CalendarMonth = ((Months - (CalendarYear * 12)) + 1)
  If ((CalendarYear < 100) Or (CalendarYear > 9999)) Then Err.Raise 5
  Days = (DateDayNumber(CalendarYear, CalendarMonth, 1) + (DayValue - 1))
  If ((Days < -657434) Or (Days > 2958465)) Then Err.Raise 5
  DateSerial = Days
End Function

'Returns the Date of a time (VB6: TimeSerial): all its seconds divided by 86400, so it may be over a day or
'below 0 (TimeSerial(-1, 0, 0) is -0.04166..., as in VB6).
Public Function TimeSerial(ByVal HourValue As Integer, ByVal MinuteValue As Integer, ByVal SecondValue As Integer) As Date
  TimeSerial = ((((HourValue * 3600) + (MinuteValue * 60)) + SecondValue) / 86400)
End Function

'Returns a value as a Date (VB6: CDate): a number as it is (error 6 outside the dates), a String read as ISO
'(error 13 otherwise), True as -1; the conversion is made before the call.
Public Function CDate(ByVal D As Date) As Date
  CDate = D
End Function

'Returns the date of a String read as a Date, without its time (VB6: DateValue; "1899-12-29 06:00" is -1). A
'Date passed is its text, a number too, so DateValue(46367.6) is error 13, as in VB6.
Public Function DateValue(ByVal Text As String) As Date
  Dim Value As Double

  'DateRead gives False instead of raising; error 13 is raised here, so the caller's statement fails as in VB6.
  If Not DateRead(StrPtr(Text), Value) Then Err.Raise 13
  DateValue = DateWholeDays(Value)
End Function

'Returns the time of a String read as a Date, without its date, in whole seconds: always from 0 to below 1
'(VB6: TimeValue; "1899-12-29 06:00" is 0.25).
Public Function TimeValue(ByVal Text As String) As Date
  Dim Value As Double
  Dim Days As Long
  Dim Seconds As Long

  If Not DateRead(StrPtr(Text), Value) Then Err.Raise 13
  DateParts Value, Days, Seconds
  TimeValue = (Seconds / 86400)
End Function

'Tells whether a String can be read as a Date: ISO, as StringToDate reads it (Variants.bas: IsDate).
Public Function DateIsText(ByRef Text As String) As Boolean
  Dim Value As Double

  DateIsText = DateRead(StrPtr(Text), Value)
End Function

'Gives the parts of a Date that Format writes (Formatting): the days since 1899-12-30 and the seconds of the
'time, rounded as every part of a Date is (DateParts), and the year, month and day. Returns False, and gives
'nothing, for a value outside the dates (Format then raises VB6's error 6).
Public Function DateFields(ByVal Value As Double, ByRef Days As Long, ByRef Seconds As Long, ByRef CalendarYear As Long, ByRef CalendarMonth As Long, ByRef CalendarDay As Long) As Boolean
  If DateIsOutside(Value) Then Exit Function
  DateParts Value, Days, Seconds
  DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
  DateFields = True
End Function

'Reads a String as a Date as storing it in a Date does (StringToDate): returns True and sets Value, or False when
'it is no date (Format).
Public Function DateTextValue(ByRef Text As String, ByRef Value As Double) As Boolean
  DateTextValue = DateRead(StrPtr(Text), Value)
End Function

'Returns the PC's date and time now, to the whole second (VB6: Now).
Public Function Now() As Date
  Dim Days As Long
  Dim Milliseconds As Long

  DateClock Days, Milliseconds
  Now = (Days + ((Milliseconds \ 1000) / 86400))
End Function

'Returns the PC's time now, to the whole second, on 1899-12-30 (VB6: Time).
Public Function Time() As Date
  Dim Days As Long
  Dim Milliseconds As Long

  DateClock Days, Milliseconds
  Time = ((Milliseconds \ 1000) / 86400)
End Function

'Returns the seconds since midnight on the PC's clock, with their fraction (VB6: Timer).
Public Function Timer() As Single
  Dim Days As Long
  Dim Milliseconds As Long

  DateClock Days, Milliseconds
  Timer = (Milliseconds / 1000)
End Function

'Returns the name of a month (1 to 12, else error 5) in the PC's language, or its short form (VB6: MonthName;
'the owner chose the PC's language, 2026-12-11). Without memory: error 7 (Platform gives "", never a cut name).
Public Function MonthName(ByVal CalendarMonth As Long, Optional ByVal Abbreviate As Boolean = False) As String
  If ((CalendarMonth < 1) Or (CalendarMonth > 12)) Then Err.Raise 5
  MonthName = PlatformMonthName(CalendarMonth, Abbreviate)
  If (Len(MonthName) = 0) Then Err.Raise 7
End Function

'Returns the name of a day of the week in the PC's language, or its short form (VB6: WeekdayName). DayOfWeek
'(1 to 7, else error 5) counts from FirstDayOfWeek: vbSunday (1) to vbSaturday (7), or the PC's first day of
'the week (0, vbUseSystemDayOfWeek, without it); another is error 5. Without memory: error 7.
Public Function WeekdayName(ByVal DayOfWeek As Long, Optional ByVal Abbreviate As Boolean = False, Optional ByVal FirstDayOfWeek As Long = 0) As String
  Dim Sunday1 As Long

  If ((DayOfWeek < 1) Or (DayOfWeek > 7)) Then Err.Raise 5
  If (FirstDayOfWeek = 0) Then FirstDayOfWeek = PlatformFirstDayOfWeek()
  If (FirstDayOfWeek = 0) Then Err.Raise 7
  If ((FirstDayOfWeek < 1) Or (FirstDayOfWeek > 7)) Then Err.Raise 5
  'The day as VB6 numbers it (1 Sunday), then as Platform does (1 Monday).
  Sunday1 = ((((FirstDayOfWeek - 1) + (DayOfWeek - 1)) Mod 7) + 1)
  WeekdayName = PlatformDayName((((Sunday1 + 5) Mod 7) + 1), Abbreviate)
  If (Len(WeekdayName) = 0) Then Err.Raise 7
End Function

'Returns the PC's date today (VB6: Date; the compiler calls it for Date, a keyword).
Private Function DateToday() As Date
  Dim Days As Long
  Dim Milliseconds As Long

  DateClock Days, Milliseconds
  DateToday = Days
End Function

'Returns the PC's date today as "mm-dd-yyyy" (VB6: Date$, the same on every PC; the compiler calls it for
'Date$). Without memory: error 7.
Private Function DateTodayText() As String
  Dim Days As Long
  Dim Milliseconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long

  DateClock Days, Milliseconds
  DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
  DateTodayText = DateDigits(CalendarMonth, 2) & "-" & DateDigits(CalendarDay, 2) & "-" & DateDigits(CalendarYear, 4)
  If (Len(DateTodayText) <> 10) Then Err.Raise 7
End Function

'Returns the PC's time now as "hh:mm:ss", 24 hours (VB6: Time$; the compiler calls it for Time$). Without
'memory: error 7.
Private Function DateClockText() As String
  Dim Days As Long
  Dim Milliseconds As Long

  DateClock Days, Milliseconds
  DateClockText = DateTimeText((Milliseconds \ 1000))
  If (Len(DateClockText) <> 8) Then Err.Raise 7
End Function

'Sets the PC's date to the day of a Date, keeping the time (VB6: Date = D; the compiler calls it for that).
'Error 70 when the program may not set the clock (it needs administrator's rights), 5 for a day Windows does
'not take (before 1601, or 9999-12-31).
Private Sub DateSetToday(ByVal D As Date)
  Dim Days As Long
  Dim Seconds As Long
  Dim Today As Long
  Dim Milliseconds As Long
  Dim Problem As Long

  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  DateClock Today, Milliseconds
  Problem = DateSetClockTo(Days, Milliseconds)
  If (Problem <> 0) Then Err.Raise Problem
End Sub

'Sets the PC's time to the time of a Date (to the whole second), keeping the date (VB6: Time = T; the compiler
'calls it for that). Errors as DateSetToday.
Private Sub DateSetClock(ByVal T As Date)
  Dim Days As Long
  Dim Seconds As Long
  Dim Today As Long
  Dim Milliseconds As Long
  Dim Problem As Long

  If DateIsOutside(T) Then Err.Raise 5
  DateParts T, Days, Seconds
  DateClock Today, Milliseconds
  Problem = DateSetClockTo(Today, (Seconds * 1000))
  If (Problem <> 0) Then Err.Raise Problem
End Sub

'Sets the PC's date from text as Date$ gives it (VB6: Date$ = "12-11-2026"; the compiler calls it for that):
'month, day and year in that order, parted by - or /, the month and day with one or two digits, the year as
'written (VB6 reads "7-8-36" as 1936 by a setting of the PC; here it is the year 36, which Windows does not
'take). Other text, or a day that does not exist, is error 5 (VB6); errors of setting as DateSetToday.
Private Sub DateSetTodayText(ByVal Text As String)
  Dim Address As LongPtr
  Dim Length As LongLong
  Dim Position As LongLong
  Dim Count As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long
  Dim CalendarYear As Long
  Dim Separator As Long
  Dim Today As Long
  Dim Milliseconds As Long
  Dim Problem As Long

  Address = StrPtr(Text)
  Length = Len(Text)
  DateSkipSpaces Address, Length, Position
  CalendarMonth = DateNumber(Address, Length, Position, Count)
  If ((Count < 1) Or (Count > 2)) Then Err.Raise 5
  Separator = DateCode(Address, Position, Length)
  If ((Separator <> 45) And (Separator <> 47)) Then Err.Raise 5
  Position = (Position + 1)
  CalendarDay = DateNumber(Address, Length, Position, Count)
  If ((Count < 1) Or (Count > 2)) Then Err.Raise 5
  If (DateCode(Address, Position, Length) <> Separator) Then Err.Raise 5
  Position = (Position + 1)
  CalendarYear = DateNumber(Address, Length, Position, Count)
  If ((Count < 1) Or (Count > 4)) Then Err.Raise 5
  DateSkipSpaces Address, Length, Position
  If (Position < Length) Then Err.Raise 5
  If Not IsDateDay(CalendarYear, CalendarMonth, CalendarDay) Then Err.Raise 5
  If (CalendarYear < 100) Then Err.Raise 5
  DateClock Today, Milliseconds
  Problem = DateSetClockTo(DateDayNumber(CalendarYear, CalendarMonth, CalendarDay), Milliseconds)
  If (Problem <> 0) Then Err.Raise Problem
End Sub

'Sets the PC's time from text as Time$ gives it (VB6: Time$ = "14:30:05"; the compiler calls it for that):
'hours (0 to 23, one or two digits), minutes and maybe seconds (two digits each), parted by colons. Other text
'is error 5 (VB6: "9:10:11 PM" and "25:00:00" too); errors of setting as DateSetToday.
Private Sub DateSetClockText(ByVal Text As String)
  Dim Address As LongPtr
  Dim Length As LongLong
  Dim Position As LongLong
  Dim Count As Long
  Dim Hours As Long
  Dim Minutes As Long
  Dim Seconds As Long
  Dim Today As Long
  Dim Milliseconds As Long
  Dim Problem As Long

  Address = StrPtr(Text)
  Length = Len(Text)
  DateSkipSpaces Address, Length, Position
  Hours = DateNumber(Address, Length, Position, Count)
  If ((Count < 1) Or (Count > 2) Or (Hours > 23)) Then Err.Raise 5
  If (DateCode(Address, Position, Length) <> 58) Then Err.Raise 5
  Position = (Position + 1)
  Minutes = DateNumber(Address, Length, Position, Count)
  If ((Count <> 2) Or (Minutes > 59)) Then Err.Raise 5
  If (DateCode(Address, Position, Length) = 58) Then
    Position = (Position + 1)
    Seconds = DateNumber(Address, Length, Position, Count)
    If ((Count <> 2) Or (Seconds > 59)) Then Err.Raise 5
  End If
  DateSkipSpaces Address, Length, Position
  If (Position < Length) Then Err.Raise 5
  DateClock Today, Milliseconds
  Problem = DateSetClockTo(Today, (((((Hours * 60) + Minutes) * 60) + Seconds) * 1000))
  If (Problem <> 0) Then Err.Raise Problem
End Sub

'Sets the PC's clock to a day (days since 1899-12-30) and the milliseconds since midnight; returns 0, or the
'error Platform gives (70: the program may not; 5: the system does not take the day), for the caller to raise.
Private Function DateSetClockTo(ByVal Days As Long, ByVal Milliseconds As Long) As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long

  DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
  DateSetClockTo = PlatformSetLocalTime(CalendarYear, CalendarMonth, CalendarDay, Milliseconds)
End Function

'Gives the PC's clock now: the day (days since 1899-12-30) and the milliseconds since midnight.
Private Sub DateClock(ByRef Days As Long, ByRef Milliseconds As Long)
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long

  PlatformLocalTime CalendarYear, CalendarMonth, CalendarDay, Milliseconds
  Days = DateDayNumber(CalendarYear, CalendarMonth, CalendarDay)
End Sub

'Returns a Date with Number intervals added (VB6: DateAdd). Interval, in any case: "yyyy" years, "q" quarters,
'"m" months, "y", "d" or "w" days, "ww" weeks, "h" hours, "n" minutes, "s" seconds; another is error 5. Number is
'cut to a whole number (1.5 is 1, -1.5 is -1); one beyond a LongLong is error 6 (VB6: beyond a Long, a 32-bit
'limit). A result outside the dates is error 5. Years, quarters and months keep the time and the day of the
'month, or the month's last day (Jan 31 + 1 month is Feb 28). The others add on a line of time, so before
'1899-12-30 an hour later is an hour later; their result is VB6's to the last bit (measured 2026-12-11, 687
'results): VB6 adds in the x87's 80-bit registers, and DateLinearAdd works that rounding out exactly.
Public Function DateAdd(ByVal Interval As String, ByVal Number As Double, ByVal D As Date) As Date
  Dim Kind As Long
  Dim Count As LongLong
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long
  Dim Months As LongLong
  Dim Last As Long
  Dim Linear As Double
  Dim Part As Double
  Dim High As Double
  Dim Low As Double

  Kind = DateIntervalKind(Interval)
  If (Kind = 0) Then Err.Raise 5
  If DateIsOutside(D) Then Err.Raise 5
  If ((Number >= 9.2233720368547758E+18) Or (Number <= -9.2233720368547758E+18)) Then Err.Raise 6
  Count = Fix(Number)
  If (Kind <= DATE_MONTH) Then
    'No count of months that big can stay within the dates.
    If ((Count > 120000) Or (Count < -120000)) Then Err.Raise 5
    If (Kind = DATE_YEAR) Then Months = (Count * 12)
    If (Kind = DATE_QUARTER) Then Months = (Count * 3)
    If (Kind = DATE_MONTH) Then Months = Count
    DateParts D, Days, Seconds
    DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
    Months = (((CalendarYear * 12) + (CalendarMonth - 1)) + Months)
    If ((Months < 1200) Or (Months > 119999)) Then Err.Raise 5
    CalendarYear = (Months \ 12)
    CalendarMonth = ((Months Mod 12) + 1)
    Last = DateMonthLength(CalendarYear, CalendarMonth)
    If (CalendarDay > Last) Then CalendarDay = Last
    Days = DateDayNumber(CalendarYear, CalendarMonth, CalendarDay)
    If (Days < 0) Then
      DateAdd = (Days - (Seconds / 86400))
    Else
      DateAdd = (Days + (Seconds / 86400))
    End If
    Exit Function
  End If
  'Days on the line of time: -1.25 (1899-12-29 06:00) is -0.75.
  If (D < 0) Then
    Linear = Fix(D)
    Linear = ((Linear - D) + Linear)
  Else
    Linear = D
  End If
  If (Kind <= DATE_WEEK) Then
    'Beyond 3615900 days (the dates' whole width) the result is outside them.
    If ((Count > 3615900) Or (Count < -3615900)) Then Err.Raise 5
    If (Kind = DATE_WEEK) Then Count = (Count * 7)
    High = Count
    Low = 0
  Else
    If ((Count > 312413760000) Or (Count < -312413760000)) Then Err.Raise 5
    'VB6's steps: seconds to minutes to hours in Doubles, then hours to days in 80 bits.
    Part = Count
    If (Kind = DATE_SECOND) Then Part = ((Part * (1 / 60)) * (1 / 60))
    If (Kind = DATE_MINUTE) Then Part = (Part * (1 / 60))
    DateTwoProduct Part, (1 / 24), High, Low
    DateRound64 High, Low, 0
  End If
  Linear = DateLinearAdd(Linear, High, Low)
  If ((Linear < -657434) Or (Linear >= 2958466)) Then Err.Raise 5
  If (Linear < 0) Then
    Part = Int(Linear)
    DateAdd = (Part - (Linear - Part))
  Else
    DateAdd = Linear
  End If
End Function

'Returns the number of intervals between two Dates (VB6: DateDiff), negative when Date2 is the earlier, as a
'LongLong (VB6: a Long, a Double when it does not fit). Interval as for DateAdd. Both times are rounded to whole
'seconds first, as every part of a Date is. "yyyy", "q", "m": the calendar's years, quarters or months between
'(Dec 31 to Jan 1 is 1 year); "y", "d": days between their days; "w": the days divided by 7, toward 0; "ww":
'weeks between their weeks' first days, FirstDayOfWeek as for Weekday (1 Sunday without it). "h", "n", "s":
'the hours, minutes or seconds between, counted on the line of time: corrected from VB6 (owner, 2026-12-11),
'which is one off across 1899-12-30 and for a negative time on that day. FirstWeekOfYear (0 to 3) changes
'nothing, as in VB6; another is error 5.
Public Function DateDiff(ByVal Interval As String, ByVal Date1 As Date, ByVal Date2 As Date, Optional ByVal FirstDayOfWeek As Long = 1, Optional ByVal FirstWeekOfYear As Long = 1) As LongLong
  Dim Kind As Long
  Dim Days1 As Long
  Dim Seconds1 As Long
  Dim Days2 As Long
  Dim Seconds2 As Long
  Dim Year1 As Long
  Dim Month1 As Long
  Dim Year2 As Long
  Dim Month2 As Long
  Dim CalendarDay As Long
  Dim Time1 As LongLong
  Dim Time2 As LongLong

  Kind = DateIntervalKind(Interval)
  If (Kind = 0) Then Err.Raise 5
  If (FirstDayOfWeek = 0) Then FirstDayOfWeek = PlatformFirstDayOfWeek()
  If (FirstDayOfWeek = 0) Then Err.Raise 7
  If ((FirstDayOfWeek < 1) Or (FirstDayOfWeek > 7)) Then Err.Raise 5
  If ((FirstWeekOfYear < 0) Or (FirstWeekOfYear > 3)) Then Err.Raise 5
  If DateIsOutside(Date1) Then Err.Raise 5
  DateParts Date1, Days1, Seconds1
  If DateIsOutside(Date2) Then Err.Raise 5
  DateParts Date2, Days2, Seconds2
  Select Case Kind
    Case DATE_YEAR, DATE_QUARTER, DATE_MONTH
      DateFromDay Days1, Year1, Month1, CalendarDay
      DateFromDay Days2, Year2, Month2, CalendarDay
      If (Kind = DATE_YEAR) Then DateDiff = (Year2 - Year1)
      If (Kind = DATE_QUARTER) Then DateDiff = (((Year2 * 4) + ((Month2 - 1) \ 3)) - ((Year1 * 4) + ((Month1 - 1) \ 3)))
      If (Kind = DATE_MONTH) Then DateDiff = (((Year2 * 12) + Month2) - ((Year1 * 12) + Month1))
    Case DATE_DAYOFYEAR, DATE_DAY
      DateDiff = (Days2 - Days1)
    Case DATE_WEEKDAY
      DateDiff = ((Days2 - Days1) \ 7)
    Case DATE_WEEK
      Days1 = (Days1 - (DateWeekday(Days1, FirstDayOfWeek) - 1))
      Days2 = (Days2 - (DateWeekday(Days2, FirstDayOfWeek) - 1))
      DateDiff = ((Days2 - Days1) \ 7)
    Case Else
      Time1 = Days1
      Time1 = ((Time1 * 86400) + Seconds1)
      Time2 = Days2
      Time2 = ((Time2 * 86400) + Seconds2)
      If (Kind = DATE_HOUR) Then DateDiff = (DateFloorDivide(Time2, 3600) - DateFloorDivide(Time1, 3600))
      If (Kind = DATE_MINUTE) Then DateDiff = (DateFloorDivide(Time2, 60) - DateFloorDivide(Time1, 60))
      If (Kind = DATE_SECOND) Then DateDiff = (Time2 - Time1)
  End Select
End Function

'Returns one part of a Date (VB6: DatePart). Interval as for DateAdd: "yyyy" the year, "q" the quarter (1 to 4),
'"m" the month, "y" the day of the year, "d" the day of the month, "w" the day of the week (as Weekday), "ww"
'the week of the year, "h", "n", "s" the hour, minute and second (the time rounded to whole seconds, as Second).
'FirstDayOfWeek as for Weekday; FirstWeekOfYear: vbFirstJan1 (1, without it) week 1 holds January 1,
'vbFirstFourDays (2) the first week with four days of the year (ISO with vbMonday), vbFirstFullWeek (3) the
'first whole week, vbUseSystem (0) the PC's setting; another is error 5. A day before week 1 is in the year
'before's last week. Corrected from VB6 (owner, 2026-12-11): with vbFirstFourDays a day in the next year's week
'1 is week 1 (2003-12-29 with vbMonday is week 1; VB6 says 53).
Public Function DatePart(ByVal Interval As String, ByVal D As Date, Optional ByVal FirstDayOfWeek As Long = 1, Optional ByVal FirstWeekOfYear As Long = 1) As Integer
  Dim Kind As Long
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long
  Dim WeekStart As Long

  Kind = DateIntervalKind(Interval)
  If (Kind = 0) Then Err.Raise 5
  If (FirstDayOfWeek = 0) Then FirstDayOfWeek = PlatformFirstDayOfWeek()
  If (FirstDayOfWeek = 0) Then Err.Raise 7
  If ((FirstDayOfWeek < 1) Or (FirstDayOfWeek > 7)) Then Err.Raise 5
  If (FirstWeekOfYear = 0) Then FirstWeekOfYear = PlatformFirstWeekOfYear()
  If (FirstWeekOfYear = 0) Then Err.Raise 7
  If ((FirstWeekOfYear < 1) Or (FirstWeekOfYear > 3)) Then Err.Raise 5
  If DateIsOutside(D) Then Err.Raise 5
  DateParts D, Days, Seconds
  DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
  Select Case Kind
    Case DATE_YEAR
      DatePart = CalendarYear
    Case DATE_QUARTER
      DatePart = (((CalendarMonth - 1) \ 3) + 1)
    Case DATE_MONTH
      DatePart = CalendarMonth
    Case DATE_DAYOFYEAR
      DatePart = ((Days - DateDayNumber(CalendarYear, 1, 1)) + 1)
    Case DATE_DAY
      DatePart = CalendarDay
    Case DATE_WEEKDAY
      DatePart = DateWeekday(Days, FirstDayOfWeek)
    Case DATE_WEEK
      WeekStart = DateFirstWeekStart(CalendarYear, FirstDayOfWeek, FirstWeekOfYear)
      If (Days < WeekStart) Then
        WeekStart = DateFirstWeekStart((CalendarYear - 1), FirstDayOfWeek, FirstWeekOfYear)
      ElseIf ((FirstWeekOfYear = 2) And (CalendarYear < 9999)) Then
        If (Days >= DateFirstWeekStart((CalendarYear + 1), FirstDayOfWeek, FirstWeekOfYear)) Then WeekStart = Days
      End If
      DatePart = (((Days - WeekStart) \ 7) + 1)
    Case DATE_HOUR
      DatePart = (Seconds \ 3600)
    Case DATE_MINUTE
      DatePart = ((Seconds \ 60) Mod 60)
    Case Else
      DatePart = (Seconds Mod 60)
  End Select
End Function

'Returns a Date as a new String, as VB6 writes it but in ISO: "2026-12-11 14:30:05", the date alone when the
'time is 0, the time alone ("14:30:05") on 1899-12-30. The time is rounded to whole seconds, halves up, and a
'whole day of it moves to the next day, but not past 9999-12-31 (VB6, measured 2026-12-11). Without memory:
'error 7. The text is one String of its final length, its characters written in place (T41, measured
'2026-12-17: 1,000,000 dates with a time took 0.5 s joined from about 20 small Strings; VB6 0.26 s).
Private Function StringFromDate(ByVal Value As Double) As String
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long
  Dim Length As Long
  Dim Address As LongPtr

  If DateIsOutside(Value) Then Err.Raise 5
  DateParts Value, Days, Seconds
  If (Days = 0) Then
    Length = 8
  ElseIf (Seconds > 0) Then
    Length = 19
  Else
    Length = 10
  End If
  StringFromDate = Space$(Length)
  If (Len(StringFromDate) <> Length) Then Err.Raise 7
  Address = StrPtr(StringFromDate)
  If (Days <> 0) Then
    '"2026-12-11", then a space and the time at character 11.
    DateFromDay Days, CalendarYear, CalendarMonth, CalendarDay
    DatePutDigits Address, CalendarYear, 4
    PokeInteger (Address + 8), 45
    DatePutDigits (Address + 10), CalendarMonth, 2
    PokeInteger (Address + 14), 45
    DatePutDigits (Address + 16), CalendarDay, 2
    Address = (Address + 22)
  End If
  If (Length <> 10) Then DatePutTime Address, Seconds
End Function

'Returns a String read as a Date (VB6: storing a String in a Date, CDate): an ISO date ("2026-12-11", the month
'and day with one or two digits), maybe followed by spaces and a time ("14:30:05" or "14:30"), or a time alone,
'with spaces around. Anything else, and a date or time that does not exist, is error 13 (Type mismatch).
Private Function StringToDate(ByVal Text As LongPtr) As Double
  Dim Value As Double

  If Not DateRead(Text, Value) Then Err.Raise 13
  StringToDate = Value
End Function

'Returns a String read as a Date where an operator compares it with a Date or adds it to one ("2000-01-02" =
'#1/2/2000#, "12" + D; the compiler calls it, modEmit EmitTextOperands): a date's text as StringToDate reads it,
'else a number of days as a String stored in a Double reads it. VB6 reads both there (measured 2026-12-20:
'"36527" = #1/2/2000# is True, "12" + #1/2/2000# is 2000-01-14). Anything else, and a number outside the dates,
'is error 13 (VB6: "1e300" + D and "-700000" + D are 13); without memory to read it, error 7.
Private Function StringToDateOrDays(ByVal Text As LongPtr) As Double
  Dim Value As Double
  Dim Held As String

  On Error GoTo Failed
  If DateRead(Text, Value) Then
    StringToDateOrDays = Value
    Exit Function
  End If
  'Held borrows Text's characters for the reading (it is no String of its own) and gives them back at once.
  PokeLongLong VarPtr(Held), Text
  Value = Held
  PokeLongLong VarPtr(Held), 0
  If DateIsOutside(Value) Then Err.Raise 13
  StringToDateOrDays = Value
  Exit Function
Failed:
  PokeLongLong VarPtr(Held), 0
  If (Err.Number = 7) Then Err.Raise 7
  Err.Raise 13
End Function

'Reads a String (Text: its address, 0 for the empty one) as StringToDate does: returns True and sets Value, or
'False when it is no date.
Private Function DateRead(ByVal Text As LongPtr, ByRef Value As Double) As Boolean
  Dim Length As LongLong
  Dim Position As LongLong
  Dim First As Long
  Dim Count As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long
  Dim Days As Long
  Dim Hours As Long
  Dim Minutes As Long
  Dim Seconds As Long
  Dim HasTime As Boolean
  Dim Fraction As Double

  If (Text = 0) Then Exit Function
  Length = PeekLongLong(Text - 8)
  'Spaces at the end are left out; Position walks the text (0 is the first character).
  Do While (Length > 0)
    If (DateCode(Text, (Length - 1), Length) <> 32) Then Exit Do
    Length = (Length - 1)
  Loop
  DateSkipSpaces Text, Length, Position
  First = DateNumber(Text, Length, Position, Count)
  If (Count = 0) Then Exit Function
  If (DateCode(Text, Position, Length) = 45) Then
    'Year-month-day.
    If (Count <> 4) Then Exit Function
    CalendarYear = First
    Position = (Position + 1)
    CalendarMonth = DateNumber(Text, Length, Position, Count)
    If ((Count = 0) Or (Count > 2)) Then Exit Function
    If (DateCode(Text, Position, Length) <> 45) Then Exit Function
    Position = (Position + 1)
    CalendarDay = DateNumber(Text, Length, Position, Count)
    If ((Count = 0) Or (Count > 2)) Then Exit Function
    If ((CalendarYear < 100) Or Not IsDateDay(CalendarYear, CalendarMonth, CalendarDay)) Then Exit Function
    Days = DateDayNumber(CalendarYear, CalendarMonth, CalendarDay)
    If (Position < Length) Then
      If (DateCode(Text, Position, Length) <> 32) Then Exit Function
      DateSkipSpaces Text, Length, Position
      Hours = DateNumber(Text, Length, Position, Count)
      If (Count = 0) Then Exit Function
      HasTime = True
    End If
  Else
    Hours = First
    HasTime = True
  End If
  If HasTime Then
    If ((Count > 2) Or (DateCode(Text, Position, Length) <> 58)) Then Exit Function
    Position = (Position + 1)
    Minutes = DateNumber(Text, Length, Position, Count)
    If ((Count = 0) Or (Count > 2)) Then Exit Function
    If (DateCode(Text, Position, Length) = 58) Then
      Position = (Position + 1)
      Seconds = DateNumber(Text, Length, Position, Count)
      If ((Count = 0) Or (Count > 2)) Then Exit Function
    End If
    If ((Hours > 23) Or (Minutes > 59) Or (Seconds > 59)) Then Exit Function
  End If
  If (Position < Length) Then Exit Function
  'As the compiler works out a date written in a program (modDate.DateBits).
  Fraction = ((((Hours * 3600) + (Minutes * 60)) + Seconds) / 86400)
  If (Days < 0) Then
    Value = (Days - Fraction)
  Else
    Value = (Days + Fraction)
  End If
  DateRead = True
End Function

'Splits a Date into its day (days since 1899-12-30) and the seconds of its time, rounded to whole seconds; a
'whole day of them moves to the next day, but not past 9999-12-31 (23:59:59 then). Every part of a Date and
'its text come from here. Rounded as VB6 does (measured 2026-12-11, 105 random dates of 105): half a second is
'added to the Double, away from zero, and the result cut to whole seconds, so a time a hair under a half that
'this addition rounds up goes up. Day(0.999995) is 31 and Day(-1.99999999) is 30 (the next day, also before
'1899-12-30). Value must be a date: each caller checks that first (DateIsOutside).
Private Sub DateParts(ByVal Value As Double, ByRef Days As Long, ByRef Seconds As Long)
  Dim Rounded As Double
  Dim RoundedDays As Long
  Dim Fraction As Double
  Dim Scaled As Double

  Days = DateWholeDays(Value)
  If (Value < 0) Then
    Rounded = (Value - (0.5 / 86400))
  Else
    Rounded = (Value + (0.5 / 86400))
  End If
  RoundedDays = DateWholeDays(Rounded)
  If (RoundedDays <> Days) Then
    Seconds = 86400
  Else
    Fraction = (Rounded - Days)
    If (Fraction < 0) Then Fraction = -Fraction
    'Cut to whole seconds (storing a Double in a Long rounds it).
    Scaled = (Fraction * 86400)
    Seconds = Scaled
    If (Seconds > Scaled) Then Seconds = (Seconds - 1)
  End If
  If (Seconds >= 86400) Then
    If (Days < 2958465) Then
      Days = (Days + 1)
      Seconds = 0
    Else
      Seconds = 86399
    End If
  End If
End Sub

'Tells whether a Date is outside the dates: at or below -657435 (before 0100-01-01) or at or above 2958466
'(after 9999-12-31). A Date variable can hold one when a For counter steps past the last date (VB6 the same);
'its parts, its text, DateAdd and DateDiff of it are then error 5 (VB6, measured 2026-12-11). Each Public
'procedure checks it with this function and raises the error 5 itself.
Private Function DateIsOutside(ByVal Value As Double) As Boolean
  DateIsOutside = ((Value <= -657435) Or (Value >= 2958466))
End Function

'Returns the kind of an interval of DateAdd, DateDiff and DatePart (DATE_YEAR to DATE_SECOND), in any case, or 0
'for none. Reads the characters where they are, so it needs no memory.
Private Function DateIntervalKind(ByRef Interval As String) As Long
  Dim Address As LongPtr
  Dim Length As LongLong
  Dim First As Long

  Address = StrPtr(Interval)
  Length = Len(Interval)
  First = DateLowerCode(Address, 0, Length)
  Select Case Length
    Case 1
      Select Case First
        Case 113
          DateIntervalKind = DATE_QUARTER
        Case 109
          DateIntervalKind = DATE_MONTH
        Case 121
          DateIntervalKind = DATE_DAYOFYEAR
        Case 100
          DateIntervalKind = DATE_DAY
        Case 119
          DateIntervalKind = DATE_WEEKDAY
        Case 104
          DateIntervalKind = DATE_HOUR
        Case 110
          DateIntervalKind = DATE_MINUTE
        Case 115
          DateIntervalKind = DATE_SECOND
      End Select
    Case 2
      If ((First = 119) And (DateLowerCode(Address, 1, Length) = 119)) Then DateIntervalKind = DATE_WEEK
    Case 4
      If ((First = 121) And (DateLowerCode(Address, 1, Length) = 121) And (DateLowerCode(Address, 2, Length) = 121) And (DateLowerCode(Address, 3, Length) = 121)) Then DateIntervalKind = DATE_YEAR
  End Select
End Function

'Returns the character of a String at Position as DateCode does, with A to Z as a to z.
Private Function DateLowerCode(ByVal Text As LongPtr, ByVal Position As LongLong, ByVal Length As LongLong) As Long
  DateLowerCode = DateCode(Text, Position, Length)
  If ((DateLowerCode >= 65) And (DateLowerCode <= 90)) Then DateLowerCode = (DateLowerCode + 32)
End Function

'Returns Number divided by Divisor (above 0), rounded down (-1 \ 3600 is -1, not 0).
Private Function DateFloorDivide(ByVal Number As LongLong, ByVal Divisor As LongLong) As LongLong
  DateFloorDivide = (Number \ Divisor)
  If ((Number Mod Divisor) < 0) Then DateFloorDivide = (DateFloorDivide - 1)
End Function

'Returns the first day of week 1 of a year (days since 1899-12-30): FirstWeekOfYear 1, the week of January 1;
'2, the first week with four days of the year; 3, the first whole week.
Private Function DateFirstWeekStart(ByVal CalendarYear As Long, ByVal FirstDayOfWeek As Long, ByVal FirstWeekOfYear As Long) As Long
  Dim January1 As Long
  Dim Before As Long

  January1 = DateDayNumber(CalendarYear, 1, 1)
  Before = (DateWeekday(January1, FirstDayOfWeek) - 1)
  DateFirstWeekStart = (January1 - Before)
  If ((FirstWeekOfYear = 2) And (Before > 3)) Then DateFirstWeekStart = (DateFirstWeekStart + 7)
  If ((FirstWeekOfYear = 3) And (Before > 0)) Then DateFirstWeekStart = (DateFirstWeekStart + 7)
End Function

'Returns a day number on the line of time (Linear) plus High + Low, rounded as VB6's x87 does it: to 64 bits
'(its registers), then to a Double. The sum is kept exactly in Doubles first (no machine's 80-bit numbers are
'needed, so it is the same on every system).
Private Function DateLinearAdd(ByVal Linear As Double, ByVal High As Double, ByVal Low As Double) As Double
  Dim Sum As Double
  Dim Error1 As Double
  Dim Error2 As Double
  Dim Error3 As Double
  Dim Rest As Double

  DateTwoSum Linear, High, Sum, Error1
  DateTwoSum Error1, Low, Error2, Error3
  DateTwoSum Sum, Error2, High, Low
  DateTwoSum Low, Error3, Low, Rest
  DateRound64 High, Low, Rest
  'After DateRound64 High is High + Low rounded to a Double.
  DateLinearAdd = High
End Function

'Rounds the exact sum High + Low + Rest to 64 significant bits, halves to even, as the x87 does; High is that
'sum rounded to a Double and Low, Rest the parts below (each below half the last bit of the one before). The
'result is High + Low again, High being it rounded to a Double.
Private Sub DateRound64(ByRef High As Double, ByRef Low As Double, ByVal Rest As Double)
  Dim Size As Double
  Dim Scale As Double
  Dim Unit As Double
  Dim Units As Double
  Dim Below As Double
  Dim Half As Double

  If (High = 0) Then
    High = (Low + Rest)
    Low = 0
    Exit Sub
  End If
  'Scale: the power of 2 at or below the sum, so the 64th bit is worth Scale / 2^63.
  Size = High
  If (Size < 0) Then Size = -Size
  Scale = 1
  If (Size >= 1) Then
    Do While ((Scale * 2) <= Size)
      Scale = (Scale * 2)
    Loop
  Else
    Do While (Scale > Size)
      Scale = (Scale / 2)
    Loop
  End If
  If (Size = Scale) Then
    If (Low <> 0) Then
      If ((Low < 0) <> (High < 0)) Then Scale = (Scale / 2)
    ElseIf (Rest <> 0) Then
      If ((Rest < 0) <> (High < 0)) Then Scale = (Scale / 2)
    End If
  End If
  Unit = (Scale / 9.2233720368547758E+18)
  If (Unit = 0) Then
    'Below about 1E-304 the 64th bit is worth less than the smallest Double (2^-1074), of which every Double is a
    'whole number: the sum (below 2^-1011) has at most 63 bits and needs no rounding, and Low + Rest is exact.
    DateTwoSum High, (Low + Rest), High, Low
    Exit Sub
  End If
  'High is a whole number of Units; Low is rounded to one.
  Units = (Low / Unit)
  Below = Int(Units)
  Half = (Below + 0.5)
  If (Units > Half) Then
    Below = (Below + 1)
  ElseIf (Units = Half) Then
    If (Rest > 0) Then
      Below = (Below + 1)
    ElseIf (Rest = 0) Then
      If ((Below - (2 * Int(Below / 2))) <> 0) Then Below = (Below + 1)
    End If
  End If
  DateTwoSum High, (Below * Unit), High, Low
End Sub

'Adds two Doubles exactly: Sum is A + B rounded, Lost what the rounding left out (Knuth's two-sum).
Private Sub DateTwoSum(ByVal A As Double, ByVal B As Double, ByRef Sum As Double, ByRef Lost As Double)
  Dim Part As Double

  Sum = (A + B)
  Part = (Sum - A)
  Lost = ((A - (Sum - Part)) + (B - Part))
End Sub

'Multiplies two Doubles exactly: Product is A * B rounded, Lost what the rounding left out (Dekker's product,
'each number cut into two halves of 26 bits).
Private Sub DateTwoProduct(ByVal A As Double, ByVal B As Double, ByRef Product As Double, ByRef Lost As Double)
  Dim Spread As Double
  Dim HighA As Double
  Dim LowA As Double
  Dim HighB As Double
  Dim LowB As Double

  Spread = (134217729 * A)
  HighA = (Spread - (Spread - A))
  LowA = (A - HighA)
  Spread = (134217729 * B)
  HighB = (Spread - (Spread - B))
  LowB = (B - HighB)
  Product = (A * B)
  Lost = (((((HighA * HighB) - Product) + (HighA * LowB)) + (LowA * HighB)) + (LowA * LowB))
End Sub

'Returns the whole days of a Date, toward zero (-1.25 is -1: 1899-12-29).
Private Function DateWholeDays(ByVal Value As Double) As Long
  'Storing a Double in a Long rounds it.
  DateWholeDays = Value
  If ((Value >= 0) And (DateWholeDays > Value)) Then DateWholeDays = (DateWholeDays - 1)
  If ((Value < 0) And (DateWholeDays < Value)) Then DateWholeDays = (DateWholeDays + 1)
End Function

'Returns the day of the week of a day (days since 1899-12-30, a Saturday), 1 to 7 from FirstDayOfWeek (1 Sunday
'to 7 Saturday).
Private Function DateWeekday(ByVal Days As Long, ByVal FirstDayOfWeek As Long) As Long
  Dim Shifted As Long

  Shifted = (((Days + 6) - (FirstDayOfWeek - 1)) Mod 7)
  If (Shifted < 0) Then Shifted = (Shifted + 7)
  DateWeekday = (Shifted + 1)
End Function

'Returns a time of day (Seconds since midnight) as "hh:mm:ss".
Private Function DateTimeText(ByVal Seconds As Long) As String
  DateTimeText = DateDigits((Seconds \ 3600), 2) & ":" & DateDigits(((Seconds \ 60) Mod 60), 2) & ":" & DateDigits((Seconds Mod 60), 2)
End Function

'Returns a number (0 or more, at most Count digits) with zeros before it to make Count digits. Without
'memory: error 7.
Private Function DateDigits(ByVal Number As Long, ByVal Count As Long) As String
  DateDigits = Right$(String$(Count, "0") & CStr(Number), Count)
End Function

'Writes a number (0 or more, at most Count digits) as Count digits, with zeros before it, at Address (a String's
'characters, which have room for them; StringFromDate).
Private Sub DatePutDigits(ByVal Address As LongPtr, ByVal Number As Long, ByVal Count As Long)
  Dim Index As Long

  For Index = (Count - 1) To 0 Step -1
    PokeInteger (Address + (Index * 2)), (48 + (Number Mod 10))
    Number = (Number \ 10)
  Next Index
End Sub

'Writes the time of a day (seconds since midnight, below 86400) as "14:30:05" at Address (a String's characters,
'which have room for 8; StringFromDate).
Private Sub DatePutTime(ByVal Address As LongPtr, ByVal Seconds As Long)
  DatePutDigits Address, (Seconds \ 3600), 2
  PokeInteger (Address + 4), 58
  DatePutDigits (Address + 6), ((Seconds \ 60) Mod 60), 2
  PokeInteger (Address + 10), 58
  DatePutDigits (Address + 12), (Seconds Mod 60), 2
End Sub

'Works out the year, month and day of the month of a day (days since 1899-12-30, from year 100 to 9999).
Private Sub DateFromDay(ByVal Days As Long, ByRef CalendarYear As Long, ByRef CalendarMonth As Long, ByRef CalendarDay As Long)
  Dim Count As Long
  Dim Era As Long
  Dim InEra As Long
  Dim YearOfEra As Long
  Dim DayOfYear As Long
  Dim Shifted As Long

  'Days from 0000-03-01, in eras of 400 years; years counted from March, so the leap day is the last.
  Count = (Days + 693899)
  Era = (Count \ 146097)
  InEra = (Count - (Era * 146097))
  YearOfEra = ((((InEra - (InEra \ 1460)) + (InEra \ 36524)) - (InEra \ 146096)) \ 365)
  DayOfYear = (InEra - (((YearOfEra * 365) + (YearOfEra \ 4)) - (YearOfEra \ 100)))
  Shifted = (((DayOfYear * 5) + 2) \ 153)
  CalendarDay = ((DayOfYear - (((Shifted * 153) + 2) \ 5)) + 1)
  If (Shifted < 10) Then CalendarMonth = (Shifted + 3) Else CalendarMonth = (Shifted - 9)
  CalendarYear = (YearOfEra + (Era * 400))
  If (CalendarMonth <= 2) Then CalendarYear = (CalendarYear + 1)
End Sub

'Returns the number of days from 1899-12-30 to a day of the Gregorian calendar (year 100 to 9999).
Private Function DateDayNumber(ByVal CalendarYear As Long, ByVal CalendarMonth As Long, ByVal CalendarDay As Long) As Long
  Dim Shifted As Long
  Dim DayOfYear As Long

  'Years counted from March, so the leap day is the last day of the year (days from 0000-03-01).
  Shifted = CalendarYear
  If (CalendarMonth <= 2) Then Shifted = (Shifted - 1)
  If (CalendarMonth > 2) Then
    DayOfYear = ((((153 * (CalendarMonth - 3)) + 2) \ 5) + (CalendarDay - 1))
  Else
    DayOfYear = ((((153 * (CalendarMonth + 9)) + 2) \ 5) + (CalendarDay - 1))
  End If
  DateDayNumber = (((((Shifted * 365) + (Shifted \ 4)) - (Shifted \ 100)) + (Shifted \ 400)) + DayOfYear) - 693899
End Function

'Tells whether a day exists in a month of a year (1 to 9999) of the Gregorian calendar.
Private Function IsDateDay(ByVal CalendarYear As Long, ByVal CalendarMonth As Long, ByVal CalendarDay As Long) As Boolean
  Dim Last As Long

  If ((CalendarYear > 9999) Or (CalendarMonth < 1) Or (CalendarMonth > 12) Or (CalendarDay < 1)) Then Exit Function
  Last = DateMonthLength(CalendarYear, CalendarMonth)
  IsDateDay = (CalendarDay <= Last)
End Function

'Returns the number of days of a month (1 to 12) of a year of the Gregorian calendar.
Private Function DateMonthLength(ByVal CalendarYear As Long, ByVal CalendarMonth As Long) As Long
  Select Case CalendarMonth
    Case 4, 6, 9, 11
      DateMonthLength = 30
    Case 2
      If ((((CalendarYear Mod 4) = 0) And ((CalendarYear Mod 100) <> 0)) Or ((CalendarYear Mod 400) = 0)) Then DateMonthLength = 29 Else DateMonthLength = 28
    Case Else
      DateMonthLength = 31
  End Select
End Function

'Returns the character (UTF-16 code unit) of a String at Position (0 is the first), or 0 at or past Length.
Private Function DateCode(ByVal Text As LongPtr, ByVal Position As LongLong, ByVal Length As LongLong) As Long
  If (Position >= Length) Then Exit Function
  DateCode = (PeekInteger(Text + (Position * 2)) And 65535)
End Function

'Moves Position past the spaces of a String (Length characters).
Private Sub DateSkipSpaces(ByVal Text As LongPtr, ByVal Length As LongLong, ByRef Position As LongLong)
  Do While (DateCode(Text, Position, Length) = 32)
    Position = (Position + 1)
  Loop
End Sub

'Returns the value of the decimal digits of a String (Length characters) from Position on, moves Position past
'them and sets Count to their number (only the first 5 count in the value: no part of a date has more).
Private Function DateNumber(ByVal Text As LongPtr, ByVal Length As LongLong, ByRef Position As LongLong, ByRef Count As Long) As Long
  Dim Code As Long

  Count = 0
  Do
    Code = DateCode(Text, Position, Length)
    If ((Code < 48) Or (Code > 57)) Then Exit Do
    If (Count < 5) Then DateNumber = ((DateNumber * 10) + (Code - 48))
    Count = (Count + 1)
    Position = (Position + 1)
  Loop
End Function
