Attribute VB_Name = "modDate"
'Dates written in a program between # signs: reads them and works out the Double a Date holds, as VB6 does
'(measured 2026-12-11): the number of days since 1899-12-30, plus the seconds of the time divided by 86400 (minus
'them before 1899-12-30: #12/29/1899 6:00:00 AM# is -1.25), the division and the sum each rounded as Doubles.
'UBE reads the forms the VB6 IDE writes (#12/11/2026#, #12/11/2026 2:30:05 PM#, #2:30:05 PM#), ISO
'(#2026-12-11 14:30:05#) and 24-hour times (#14:30#), never with a year of one or two digits (#1/1/100#
'is the year 100).
Option Explicit

'Tells whether the text of a number token is a date (it starts with #).
Public Function IsDateText(ByVal Text As String) As Boolean
  IsDateText = (Left$(Text, 1) = "#")
End Function

'Works out the bits of a date token's text (with its # signs) as FloatBits writes a Double. Returns "" and sets
'Bits, or a message when it is no date UBE reads, or a date or time that does not exist.
Public Function DateLiteralValue(ByVal Text As String, ByRef Bits As String) As String
  Dim Inner As String
  Dim Position As Long
  Dim First As String
  Dim YearText As String
  Dim MonthText As String
  Dim DayText As String
  Dim HourText As String
  Dim MinuteText As String
  Dim SecondText As String
  Dim Days As Long
  Dim HourValue As Long
  Dim Rest As String
  Dim Last As Long
  Dim HasDate As Boolean

  DateLiteralValue = "A date is written as #12/31/2026#, #12/31/2026 2:30:05 PM#, #2:30:05 PM#, #2026-12-31 14:30:05# or #14:30#; this is " & _
    Text & "."
  If (Len(Text) < 2) Then Exit Function
  Inner = Mid$(Text, 2, (Len(Text) - 2))
  Position = 1
  SkipSpaces Inner, Position
  First = ReadDigits(Inner, Position)
  If ((Len(First) = 0) Or (Len(First) > 4)) Then Exit Function
  Select Case Mid$(Inner, Position, 1)
    Case "/"
      'Month/day/year, as the VB6 IDE writes it.
      MonthText = First
      Position = (Position + 1)
      DayText = ReadDigits(Inner, Position)
      If (Mid$(Inner, Position, 1) <> "/") Then Exit Function
      Position = (Position + 1)
      YearText = ReadDigits(Inner, Position)
      HasDate = True
    Case "-"
      'Year-month-day (ISO).
      If (Len(First) <> 4) Then Exit Function
      YearText = First
      Position = (Position + 1)
      MonthText = ReadDigits(Inner, Position)
      If (Mid$(Inner, Position, 1) <> "-") Then Exit Function
      Position = (Position + 1)
      DayText = ReadDigits(Inner, Position)
      HasDate = True
    Case ":"
      HourText = First
    Case Else
      Exit Function
  End Select
  If HasDate Then
    If ((Len(MonthText) = 0) Or (Len(MonthText) > 2) Or (Len(DayText) = 0) Or (Len(DayText) > 2) Or (Len(YearText) = 0)) Then Exit Function
    If (Len(YearText) > 4) Then
      DateLiteralValue = "A date goes from year 100 to 9999; this is " & Text & "."
      Exit Function
    End If
    'One or two digits VB6 reads by a setting of the PC; three are a year from 100 on, as the IDE writes it.
    If (Len(YearText) < 3) Then
      DateLiteralValue = "The year of a date is written with four digits (#1/1/2030#); VB6 reads a shorter year by a setting of the PC. This is " & _
        Text & "."
      Exit Function
    End If
    If (DigitsValue(YearText) < 100) Then
      DateLiteralValue = "A date goes from year 100 to 9999; this is " & Text & "."
      Exit Function
    End If
    If Not IsDayOfMonth(DigitsValue(YearText), DigitsValue(MonthText), DigitsValue(DayText)) Then
      DateLiteralValue = "The date " & Text & " does not exist."
      Exit Function
    End If
    Days = DayNumber(DigitsValue(YearText), DigitsValue(MonthText), DigitsValue(DayText))
    SkipSpaces Inner, Position
    If (Position <= Len(Inner)) Then
      HourText = ReadDigits(Inner, Position)
      If (Len(HourText) = 0) Then Exit Function
    End If
  End If
  If (Len(HourText) > 0) Then
    'The time: hours, minutes and maybe seconds, then AM or PM or nothing (24 hours).
    If ((Len(HourText) > 2) Or (Mid$(Inner, Position, 1) <> ":")) Then Exit Function
    Position = (Position + 1)
    MinuteText = ReadDigits(Inner, Position)
    If ((Len(MinuteText) = 0) Or (Len(MinuteText) > 2)) Then Exit Function
    SecondText = "0"
    If (Mid$(Inner, Position, 1) = ":") Then
      Position = (Position + 1)
      SecondText = ReadDigits(Inner, Position)
      If ((Len(SecondText) = 0) Or (Len(SecondText) > 2)) Then Exit Function
    End If
    SkipSpaces Inner, Position
    'What follows, without the spaces at its end: found first and taken off at once (until 0.0.295 one at a time, a copy
    'of the rest for each, T45 item 9).
    Last = Len(Inner)
    Do While (Last >= Position)
      If (Mid$(Inner, Last, 1) <> " ") Then Exit Do
      Last = (Last - 1)
    Loop
    Rest = FoldName(Mid$(Inner, Position, ((Last - Position) + 1)))
    HourValue = DigitsValue(HourText)
    If (Len(Rest) = 0) Then
      If (HourValue > 23) Then HourValue = -1
    ElseIf ((Rest = "am") Or (Rest = "pm")) Then
      If ((HourValue < 1) Or (HourValue > 12)) Then
        HourValue = -1
      ElseIf (HourValue = 12) Then
        If (Rest = "am") Then HourValue = 0
      ElseIf (Rest = "pm") Then
        HourValue = (HourValue + 12)
      End If
    Else
      Exit Function
    End If
    If ((HourValue < 0) Or (DigitsValue(MinuteText) > 59) Or (DigitsValue(SecondText) > 59)) Then
      DateLiteralValue = "The time in " & Text & " does not exist."
      Exit Function
    End If
    Bits = DateBits(Days, (((HourValue * 3600) + (DigitsValue(MinuteText) * 60)) + DigitsValue(SecondText)))
  Else
    If (Position <= Len(Inner)) Then Exit Function
    Bits = DateBits(Days, 0)
  End If
  DateLiteralValue = ""
End Function

'Returns the bits of the Date of a day (days since 1899-12-30) and a time (seconds since midnight), as VB6 works
'it out: the seconds / 86400 as a Double, added to the day (taken away from it before 1899-12-30).
Public Function DateBits(ByVal Days As Long, ByVal Seconds As Long) As String
  Dim Fraction As String
  Dim Result As String

  Call FloatArithmetic("/", FloatFromDecimal(CStr(Seconds), False), FloatFromDecimal("86400", False), False, Fraction)
  If (Days < 0) Then
    Call FloatArithmetic("-", FloatFromDecimal(CStr(Days), False), Fraction, False, Result)
  Else
    Call FloatArithmetic("+", FloatFromDecimal(CStr(Days), False), Fraction, False, Result)
  End If
  DateBits = Result
End Function

'Reads text as a Date the way a program reads a String into one when it runs (Dates.DateRead, UBE's CDate): an
'ISO date ("2026-12-11", the month and day with one or two digits), maybe followed by spaces and a time
'("14:30:05" or "14:30"), or a time alone, with spaces around. Returns True and sets Bits (as FloatBits writes a
'Double), or False when it is no such date, or a date or time that does not exist.
Public Function DateTextBits(ByVal Text As String, ByRef Bits As String) As Boolean
  Dim Position As Long
  Dim Digits As String
  Dim HourDigits As String
  Dim YearValue As Long
  Dim MonthValue As Long
  Dim DayValue As Long
  Dim Days As Long
  Dim Hours As Long
  Dim Minutes As Long
  Dim Seconds As Long
  Dim HasTime As Boolean

  'The spaces at its end, found first and taken off at once (until 0.0.295 one at a time, a copy of the rest for each:
  'millions of spaces took minutes, T45 item 9).
  Position = Len(Text)
  Do While (Position > 0)
    If (Mid$(Text, Position, 1) <> " ") Then Exit Do
    Position = (Position - 1)
  Loop
  If (Position < Len(Text)) Then Text = Left$(Text, Position)
  Position = 1
  SkipSpaces Text, Position
  Digits = ReadDigits(Text, Position)
  If (Len(Digits) = 0) Then Exit Function
  If (Mid$(Text, Position, 1) = "-") Then
    'Year-month-day.
    If (Len(Digits) <> 4) Then Exit Function
    YearValue = DigitsValue(Digits)
    Position = (Position + 1)
    Digits = ReadDigits(Text, Position)
    If ((Len(Digits) = 0) Or (Len(Digits) > 2)) Then Exit Function
    MonthValue = DigitsValue(Digits)
    If (Mid$(Text, Position, 1) <> "-") Then Exit Function
    Position = (Position + 1)
    Digits = ReadDigits(Text, Position)
    If ((Len(Digits) = 0) Or (Len(Digits) > 2)) Then Exit Function
    DayValue = DigitsValue(Digits)
    If ((YearValue < 100) Or Not IsDayOfMonth(YearValue, MonthValue, DayValue)) Then Exit Function
    Days = DayNumber(YearValue, MonthValue, DayValue)
    If (Position <= Len(Text)) Then
      If (Mid$(Text, Position, 1) <> " ") Then Exit Function
      SkipSpaces Text, Position
      HourDigits = ReadDigits(Text, Position)
      If (Len(HourDigits) = 0) Then Exit Function
      HasTime = True
    End If
  Else
    HourDigits = Digits
    HasTime = True
  End If
  If HasTime Then
    If ((Len(HourDigits) > 2) Or (Mid$(Text, Position, 1) <> ":")) Then Exit Function
    Hours = DigitsValue(HourDigits)
    Position = (Position + 1)
    Digits = ReadDigits(Text, Position)
    If ((Len(Digits) = 0) Or (Len(Digits) > 2)) Then Exit Function
    Minutes = DigitsValue(Digits)
    If (Mid$(Text, Position, 1) = ":") Then
      Position = (Position + 1)
      Digits = ReadDigits(Text, Position)
      If ((Len(Digits) = 0) Or (Len(Digits) > 2)) Then Exit Function
      Seconds = DigitsValue(Digits)
    End If
    If ((Hours > 23) Or (Minutes > 59) Or (Seconds > 59)) Then Exit Function
  End If
  If (Position <= Len(Text)) Then Exit Function
  Bits = DateBits(Days, (((Hours * 3600) + (Minutes * 60)) + Seconds))
  DateTextBits = True
End Function

'Writes a Date (its bits, as FloatBits writes a Double; a date from the year 100 to 9999) as CStr does in a
'program (Dates.StringFromDate): "2026-12-11 14:30:05", the date alone when the time is 0, the time alone on
'1899-12-30. The time is rounded to whole seconds as Dates.DateParts does it, with the same Double steps: half a
'second added away from zero, then cut; a whole day of it moves to the next day, but not past 9999-12-31.
Public Function DateBitsText(ByVal Bits As String) As String
  Dim Days As Long
  Dim Seconds As Long
  Dim Half As String
  Dim Rounded As String
  Dim DaysBits As String
  Dim Fraction As String
  Dim Scaled As String
  Dim Text As String
  Dim YearValue As Long
  Dim MonthValue As Long
  Dim DayValue As Long

  Call FloatTruncatedToDecimal(Bits, Text)
  Days = CLng(Text)
  Call FloatArithmetic("/", FloatFromDecimal("5", False), FloatFromDecimal("864000", False), False, Half)
  If (FloatCompare(Bits, FloatFromDecimal("0", False)) < 0) Then
    Call FloatArithmetic("-", Bits, Half, False, Rounded)
  Else
    Call FloatArithmetic("+", Bits, Half, False, Rounded)
  End If
  Call FloatTruncatedToDecimal(Rounded, Text)
  If (CLng(Text) <> Days) Then
    Seconds = 86400
  Else
    DaysBits = FloatFromDecimal(CStr(Days), False)
    Call FloatArithmetic("-", Rounded, DaysBits, False, Fraction)
    If (FloatCompare(Fraction, FloatFromDecimal("0", False)) < 0) Then Fraction = FloatNegate(Fraction)
    Call FloatArithmetic("*", Fraction, FloatFromDecimal("86400", False), False, Scaled)
    Call FloatTruncatedToDecimal(Scaled, Text)
    Seconds = CLng(Text)
  End If
  If (Seconds >= 86400) Then
    If (Days < 2958465) Then
      Days = (Days + 1)
      Seconds = 0
    Else
      Seconds = 86399
    End If
  End If
  Text = TwoDigits(Seconds \ 3600) & ":" & TwoDigits((Seconds \ 60) Mod 60) & ":" & TwoDigits(Seconds Mod 60)
  If (Days = 0) Then
    DateBitsText = Text
    Exit Function
  End If
  DayFromNumber Days, YearValue, MonthValue, DayValue
  DateBitsText = Right$("000" & CStr(YearValue), 4) & "-" & TwoDigits(MonthValue) & "-" & TwoDigits(DayValue)
  If (Seconds > 0) Then DateBitsText = DateBitsText & " " & Text
End Function

'Returns a number from 0 to 99 as two digits.
Private Function TwoDigits(ByVal Number As Long) As String
  TwoDigits = Right$("0" & CStr(Number), 2)
End Function

'Works out the year, month and day of the month of a day (days since 1899-12-30, from year 100 to 9999), as
'Dates.DateFromDay does.
Private Sub DayFromNumber(ByVal Days As Long, ByRef YearValue As Long, ByRef MonthValue As Long, ByRef DayValue As Long)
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
  DayValue = ((DayOfYear - (((Shifted * 153) + 2) \ 5)) + 1)
  If (Shifted < 10) Then MonthValue = (Shifted + 3) Else MonthValue = (Shifted - 9)
  YearValue = (YearOfEra + (Era * 400))
  If (MonthValue <= 2) Then YearValue = (YearValue + 1)
End Sub

'Returns the number of days from 1899-12-30 to a day of the Gregorian calendar (year 100 to 9999).
Public Function DayNumber(ByVal YearValue As Long, ByVal MonthValue As Long, ByVal DayValue As Long) As Long
  Dim Shifted As Long
  Dim DayOfYear As Long

  'Years counted from March, so the leap day is the last day of the year (days from 0000-03-01).
  Shifted = YearValue
  If (MonthValue <= 2) Then Shifted = (Shifted - 1)
  If (MonthValue > 2) Then
    DayOfYear = ((((153 * (MonthValue - 3)) + 2) \ 5) + (DayValue - 1))
  Else
    DayOfYear = ((((153 * (MonthValue + 9)) + 2) \ 5) + (DayValue - 1))
  End If
  DayNumber = (((((Shifted * 365) + (Shifted \ 4)) - (Shifted \ 100)) + (Shifted \ 400)) + DayOfYear) - 693899
End Function

'Tells whether a day exists in a month of a year of the Gregorian calendar.
Private Function IsDayOfMonth(ByVal YearValue As Long, ByVal MonthValue As Long, ByVal DayValue As Long) As Boolean
  Dim Last As Long

  If ((MonthValue < 1) Or (MonthValue > 12) Or (DayValue < 1)) Then Exit Function
  Select Case MonthValue
    Case 4, 6, 9, 11
      Last = 30
    Case 2
      If ((((YearValue Mod 4) = 0) And ((YearValue Mod 100) <> 0)) Or ((YearValue Mod 400) = 0)) Then Last = 29 Else Last = 28
    Case Else
      Last = 31
  End Select
  IsDayOfMonth = (DayValue <= Last)
End Function

'Returns the digits of Text from Position on (and moves Position past them).
Private Function ReadDigits(ByVal Text As String, ByRef Position As Long) As String
  Dim Start As Long

  Start = Position
  Do While (Position <= Len(Text))
    If ((Mid$(Text, Position, 1) < "0") Or (Mid$(Text, Position, 1) > "9")) Then Exit Do
    Position = (Position + 1)
  Loop
  ReadDigits = Mid$(Text, Start, (Position - Start))
End Function

'Moves Position past the spaces in Text.
Private Sub SkipSpaces(ByVal Text As String, ByRef Position As Long)
  Do While (Mid$(Text, Position, 1) = " ")
    Position = (Position + 1)
  Loop
End Sub

'Returns the value of up to 9 decimal digits.
Private Function DigitsValue(ByVal Digits As String) As Long
  Dim Index As Long

  For Index = 1 To Len(Digits)
    DigitsValue = ((DigitsValue * 10) + (AscW(Mid$(Digits, Index, 1)) - 48))
  Next Index
End Function
