Attribute VB_Name = "Formatting"
'VB6's Format and Format$ (VBA.Strings.Format), as UBE library code: a value written as text by a format. It
'follows the PC's regional settings as VB6 does (owner, 2026-12-13: "Regional, like VB6"): the decimal and
'thousands separators, the currency, the date and time patterns and separators, the names of months and days,
'read once from Platform (PlatformRegionalText). What VB6 does was measured with VB6 on a Danish PC
'(2026-12-13). Three kinds of format: number formats (0 # . , % E- E+ and literal text), text formats (@ & ! < >)
'and date formats (c d w m q y h n s ttttt AM/PM A/P AMPM / :); the first of these characters, read from the
'left, decides the kind. A format has up to four sections, split by ";". Not as VB6: no limits from VB6's
'buffers (VB6 cuts text to 255 characters, keeps a run of literal characters only modulo 256, and fails with an
'"Automation error" past a count of parts); text is read as a date as UBE reads it (ISO), as everywhere in UBE.
'A helper gives a value's error (13, 91, 438, 6) as Fault, which Format raises. A statement that fails (no memory)
'goes to the helper's handler, which raises it again, and so up to Format, which forgets what it kept from the
'call (its caches) and raises it: the program's statement fails, never with a cut or wrong text. The few helpers
'without a handler cannot fail, or (the output buffer) are checked by FormatOutString. Every variable of the
'module is PerThread (T43): each thread reads the settings once and keeps its own caches and buffers, so threads
'never share one and need no lock.
Option Explicit

'The kinds of a format (FormatKind).
Private Const KIND_NUMBER As Long = 1
Private Const KIND_TEXT As Long = 2
Private Const KIND_DATE As Long = 3

'The count of named formats ("General Number" to "Short Time"; FormatChoice).
Private Const NAMED_FORMATS As Long = 16

'What a value is to Format (FormatDigits): nothing to write (Empty, Null), a number, or text that is no number.
Private Const VALUE_NONE As Long = 0
Private Const VALUE_NUMBER As Long = 1
Private Const VALUE_TEXT As Long = 2

'The parts of a number section (FormatNumberSection).
Private Const PART_TEXT As Long = 1
Private Const PART_ZERO As Long = 2
Private Const PART_DIGIT As Long = 3
Private Const PART_POINT As Long = 4
Private Const PART_EXPONENT As Long = 5
Private Const PART_COMMA As Long = 6
Private Const PART_PERCENT As Long = 7
Private Const PART_POWER As Long = 8

'The PC's regional settings, read at the first Format (FormatLoad).
Private PerThread Loaded As Boolean
Private PerThread DecimalMark As String
Private PerThread GroupMark As String
Private PerThread GroupSizes As String
Private PerThread MoneySymbol As String
Private PerThread MoneyMark As String
Private PerThread MoneyGroupMark As String
Private PerThread MoneyGroupSizes As String
Private PerThread MoneyDigits As Long
Private PerThread MoneyPositive As Long
Private PerThread MoneyNegative As Long
Private PerThread DateMark As String
Private PerThread TimeMark As String
Private PerThread ShortDatePattern As String
Private PerThread LongDatePattern As String
Private PerThread LongTimePattern As String
Private PerThread MorningMark As String
Private PerThread EveningMark As String

'The last format FormatStyled was given and what it is (FormatChoice), so a format used again is not read again.
Private PerThread ChosenStyle As String
Private PerThread Choice As Long

'A Chr(0), which ends a format (Format).
Private PerThread NulText As String

'The last date format and what FormatDateValue reads from it each time: its first section and whether that has
'an AM/PM part.
Private PerThread DateCacheReady As Boolean
Private PerThread DateCacheStyle As String
Private PerThread DateCacheSection As String
Private PerThread DateCacheTwelve As Boolean

'The last number section FormatNumberSection was given (CacheSection), read into its parts (FormatParseSection):
'the parts and their literal texts, their count, where the point and the exponent are, the counts of whole,
'decimal and exponent places, whether it groups thousands, how far % and dividing commas move the point, the
'length of its literal texts and its count of %.
Private PerThread CacheSection As String
Private PerThread CacheReady As Boolean
Private PerThread CacheParts() As Long
Private PerThread CacheTexts() As String
Private PerThread CacheCount As Long
Private PerThread CacheHasExponent As Boolean
Private PerThread CachePointAt As Long
Private PerThread CacheExponentAt As Long
Private PerThread CacheWholeCount As Long
Private PerThread CacheDecimalCount As Long
Private PerThread CachePowerCount As Long
Private PerThread CacheGrouping As Boolean
Private PerThread CacheShift As Long
Private PerThread CacheTextLength As Long
Private PerThread CachePercentCount As Long

'The PC's grouping of thousands (GroupSizes) as numbers, read once (FormatLoad): GroupList(0) is the group
'nearest the point; a 0 repeats the one before it.
Private PerThread GroupList(0 To 63) As Long
Private PerThread GroupListCount As Long

'The result of a number or date section as it is written: OutLength character codes in OutBuffer (OutCapacity
'of them fit), made a String once at the end (FormatOutString).
Private PerThread OutBuffer() As Integer
Private PerThread OutCapacity As Long
Private PerThread OutLength As Long

'FormatNumberSection's work: the number's digits (DigitList(1) the first) and for each part what it writes
'(PlaceShown, PlaceFrom), kept so they are not made again for every call.
Private PerThread DigitList() As Long
Private PerThread DigitCapacity As Long
Private PerThread PlaceShown() As Long
Private PerThread PlaceFrom() As Long
Private PerThread PlaceCapacity As Long

'Returns a value as text by a format (VB6: Format and Format$, which are the same here: the result is always a
'String in VB6 too). Without a format (or an empty one) a number is written as CStr writes it but with the PC's
'decimal separator, a Date by the PC's short date and long time, a Boolean "True" or "False", text that is a
'number as that number, other text as it is; Empty, Null, "" and vbNullString give the null String, an
'empty result of other values the empty text (VB6). A named format ("Fixed", "Long Date", ...) or the format's
'own characters say how. Style is the format's text (a number is written as without a format
'first, as VB6 does; it ends at a Chr(0)); Null is error 94. FirstDayOfWeek (vbSunday without it, 0 the PC's)
'and FirstWeekOfYear (vbFirstJan1 without it, 0 the PC's) count the w and ww of a date format; values outside
'them are error 5 on every call. An array is error 13, an object 438 (the program's classes have no default
'member), Nothing 91; a date outside the dates error 6.
Public Function Format(Expression As Variant, Optional ByVal Style As Variant, Optional ByVal FirstDayOfWeek As Long = 1, Optional ByVal FirstWeekOfYear As Long = 1) As String
  Dim Text As String
  Dim Found As Long
  Dim Fault As Long

  On Error GoTo Failed
  If ((FirstDayOfWeek < 0) Or (FirstDayOfWeek > 7) Or (FirstWeekOfYear < 0) Or (FirstWeekOfYear > 3)) Then Err.Raise 5
  If Not Loaded Then FormatLoad
  If Not IsMissing(Style) Then
    If IsNull(Style) Then Err.Raise 94
    If (VarType(Style) = 8) Then
      Text = Style
    Else
      Text = FormatPlain(Style, False, Fault)
      If (Fault <> 0) Then Err.Raise Fault
    End If
    Found = InStr(1, Text, NulText)
    If (Found > 0) Then Text = Left$(Text, (Found - 1))
  End If
  If (Len(Text) = 0) Then
    Format = FormatPlain(Expression, False, Fault)
  Else
    Format = FormatStyled(Expression, Text, FirstDayOfWeek, FirstWeekOfYear, Fault)
  End If
  If (Fault <> 0) Then Err.Raise Fault
  'An empty result is the empty text, but the null String for an expression without text: Empty, Null, "" or
  'vbNullString (VB6, measured 2026-12-20: Format$("") null, Format$(5, ";;;") an empty text; T45 item 8).
  If (Len(Format) = 0) Then
    Format = ""
    If (IsEmpty(Expression) Or IsNull(Expression)) Then
      Format = vbNullString
    ElseIf (VarType(Expression) = 8) Then
      If (Len(Expression) = 0) Then Format = vbNullString
    End If
  End If
  Exit Function
Failed:
  'A cache may be half made: read the format again next time.
  Choice = 0
  CacheReady = False
  DateCacheReady = False
  Err.Raise Err.Number
End Function

'Reads the PC's regional settings (Platform) into this module's variables; Loaded only when all were read.
Private Sub FormatLoad()
  On Error GoTo Failed
  DecimalMark = PlatformRegionalText(1)
  If (Len(DecimalMark) = 0) Then DecimalMark = "."
  GroupMark = PlatformRegionalText(2)
  GroupSizes = PlatformRegionalText(3)
  MoneySymbol = PlatformRegionalText(4)
  MoneyMark = PlatformRegionalText(5)
  If (Len(MoneyMark) = 0) Then MoneyMark = DecimalMark
  MoneyGroupMark = PlatformRegionalText(6)
  MoneyGroupSizes = PlatformRegionalText(7)
  MoneyDigits = FormatSmallNumber(PlatformRegionalText(8), 2)
  MoneyPositive = FormatSmallNumber(PlatformRegionalText(9), 0)
  MoneyNegative = FormatSmallNumber(PlatformRegionalText(10), 1)
  DateMark = PlatformRegionalText(11)
  TimeMark = PlatformRegionalText(12)
  ShortDatePattern = PlatformRegionalText(13)
  If (Len(ShortDatePattern) = 0) Then ShortDatePattern = "yyyy-MM-dd"
  LongDatePattern = PlatformRegionalText(14)
  If (Len(LongDatePattern) = 0) Then LongDatePattern = ShortDatePattern
  LongTimePattern = PlatformRegionalText(15)
  If (Len(LongTimePattern) = 0) Then LongTimePattern = "HH:mm:ss"
  MorningMark = PlatformRegionalText(16)
  EveningMark = PlatformRegionalText(17)
  NulText = ChrW$(0)
  FormatLoadGroups
  Loaded = True
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Returns a setting's text read as a whole number of up to four digits, or Default when it is none.
Private Function FormatSmallNumber(ByVal Text As String, ByVal Default As Long) As Long
  Dim Index As Long
  Dim Code As Long

  If ((Len(Text) = 0) Or (Len(Text) > 4)) Then
    FormatSmallNumber = Default
    Exit Function
  End If
  For Index = 1 To Len(Text)
    Code = AscW(Mid$(Text, Index, 1))
    If ((Code < 48) Or (Code > 57)) Then
      FormatSmallNumber = Default
      Exit Function
    End If
    FormatSmallNumber = ((FormatSmallNumber * 10) + (Code - 48))
  Next Index
End Function

'Returns a value as text without a format (General: as the named format "General Number", where a Boolean is -1
'or 0 and a Date its number). Text that is a number is written as that number, text that is a date as that date.
Private Function FormatPlain(Value As Variant, ByVal General As Boolean, ByRef Fault As Long) As String
  Dim Whole As LongLong
  Dim Wide As Long128
  Dim Small As Single
  Dim Number As Double
  Dim Money As Currency
  Dim Text As String

  On Error GoTo Failed
  Select Case VarType(Value)
    Case 0, 1
      FormatPlain = ""
    Case 2, 3, 17, 20
      Whole = Value
      FormatPlain = CStr(Whole)
    Case 128
      Wide = Value
      FormatPlain = CStr(Wide)
    Case 14
      FormatPlain = FormatMarked(CStr(Value))
    Case 4
      Small = Value
      FormatPlain = FormatMarked(CStr(Small))
    Case 5
      Number = Value
      FormatPlain = FormatMarked(CStr(Number))
    Case 6
      Money = Value
      FormatPlain = FormatMarked(CStr(Money))
    Case 7
      Number = Value
      If General Then
        FormatPlain = FormatMarked(CStr(Number))
      Else
        FormatPlain = FormatGeneralDate(Number, Fault)
      End If
    Case 8
      Text = Value
      If FormatReadNumber(Text, General, Number) Then
        FormatPlain = FormatMarked(CStr(Number))
      ElseIf Not DateTextValue(Text, Number) Then
        FormatPlain = Text
      ElseIf General Then
        FormatPlain = FormatMarked(CStr(Number))
      Else
        FormatPlain = FormatGeneralDate(Number, Fault)
      End If
    Case 11
      If General Then
        If Value Then FormatPlain = "-1" Else FormatPlain = "0"
      ElseIf Value Then
        FormatPlain = "True"
      Else
        FormatPlain = "False"
      End If
    Case 9
      Fault = FormatObjectFault(Value)
    Case Else
      Fault = 13
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a number's text as CStr writes it (with ".") with the PC's decimal separator.
Private Function FormatMarked(ByVal Text As String) As String
  On Error GoTo Failed
  If (DecimalMark = ".") Then
    FormatMarked = Text
  Else
    FormatMarked = Replace(Text, ".", DecimalMark)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the error of an object given to Format: 91 for Nothing, 438 for an object (VB6: its default member is
'its value; the program's classes have none).
Private Function FormatObjectFault(Value As Variant) As Long
  If (VariantToObject(Value) = 0) Then
    FormatObjectFault = 91
  Else
    FormatObjectFault = 438
  End If
End Function

'Returns a value as text by a format that is not empty: a named format, else the format's own characters.
Private Function FormatStyled(Value As Variant, Style As String, ByVal FirstDayOfWeek As Long, ByVal FirstWeekOfYear As Long, ByRef Fault As Long) As String
  Dim Kind As Long

  On Error GoTo Failed
  If ((Choice = 0) Or (Style <> ChosenStyle)) Then
    Choice = 0
    Kind = FormatChoice(Style)
    ChosenStyle = Style
    Choice = Kind
  End If
  Select Case Choice
    Case 1   'General Number
      FormatStyled = FormatPlain(Value, True, Fault)
    Case 2   'Currency
      FormatStyled = FormatMoney(Value, Fault)
    Case 3   'Fixed
      FormatStyled = FormatNumberValue(Value, "0.00", Fault)
    Case 4   'Standard
      FormatStyled = FormatNumberValue(Value, "#,##0.00", Fault)
    Case 5   'Percent
      FormatStyled = FormatNumberValue(Value, "0.00%", Fault)
    Case 6   'Scientific
      FormatStyled = FormatNumberValue(Value, "0.00E+00", Fault)
    'The words of Yes/No, True/False and On/Off are English on every system, whatever the PC's language (owner,
    '2026-12-21: English on both systems; "let english be the default language in the compiler"). VB6 writes the
    'PC's words ("Ja", "Sand", "Til" on a Danish PC).
    Case 7   'Yes/No
      FormatStyled = FormatTruth(Value, "Yes", "No", Fault)
    Case 8   'True/False
      FormatStyled = FormatTruth(Value, "True", "False", Fault)
    Case 9   'On/Off
      FormatStyled = FormatTruth(Value, "On", "Off", Fault)
    Case 10   'General Date
      FormatStyled = FormatDateValue(Value, "c", FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case 11   'Long Date
      FormatStyled = FormatDateValue(Value, "dddddd", FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case 12   'Medium Date
      FormatStyled = FormatDateValue(Value, "dd-mmm-yy", FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case 13   'Short Date
      FormatStyled = FormatDateValue(Value, "ddddd", FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case 14   'Long Time
      FormatStyled = FormatDateValue(Value, "ttttt", FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case 15   'Medium Time
      FormatStyled = FormatDateValue(Value, "hh:nn AMPM", FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case 16   'Short Time
      FormatStyled = FormatDateValue(Value, "hh:nn", FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case (NAMED_FORMATS + KIND_TEXT)
      FormatStyled = FormatTextValue(Value, Style, Fault)
    Case (NAMED_FORMATS + KIND_DATE)
      FormatStyled = FormatDateValue(Value, Style, FirstDayOfWeek, FirstWeekOfYear, Fault)
    Case Else
      FormatStyled = FormatNumberValue(Value, Style, Fault)
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns what a format that is not empty is: 1 to NAMED_FORMATS a named format, in the order of FormatStyled's
'cases (either case), else NAMED_FORMATS and its kind (FormatKind).
Private Function FormatChoice(Style As String) As Long
  On Error GoTo Failed
  Select Case LCase$(Style)
    Case "general number"
      FormatChoice = 1
    Case "currency"
      FormatChoice = 2
    Case "fixed"
      FormatChoice = 3
    Case "standard"
      FormatChoice = 4
    Case "percent"
      FormatChoice = 5
    Case "scientific"
      FormatChoice = 6
    Case "yes/no"
      FormatChoice = 7
    Case "true/false"
      FormatChoice = 8
    Case "on/off"
      FormatChoice = 9
    Case "general date"
      FormatChoice = 10
    Case "long date"
      FormatChoice = 11
    Case "medium date"
      FormatChoice = 12
    Case "short date"
      FormatChoice = 13
    Case "long time"
      FormatChoice = 14
    Case "medium time"
      FormatChoice = 15
    Case "short time"
      FormatChoice = 16
    Case Else
      FormatChoice = (NAMED_FORMATS + FormatKind(Style))
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the kind of a format: the first number (0 #), text (@ & < > !) or date character (c d w m q y h n s, in
'either case, ttttt, AM/PM, A/P, AMPM) read from the left decides (VB6: "abc0" is a date format, "0 d" a number
'format with the literal d); quoted text, a character after \ or *, a [part] in brackets and other characters
'decide nothing; a format with none of them is a number format. Without memory: error 7, which goes up.
Private Function FormatKind(ByVal Style As String) As Long
  Dim Position As Long
  Dim Length As Long
  Dim Code As Long

  Length = Len(Style)
  Position = 1
  Do While (Position <= Length)
    Code = AscW(Mid$(Style, Position, 1))
    Select Case Code
      Case 34
        Position = InStr((Position + 1), Style, """")
        If (Position = 0) Then Position = Length
      Case 91
        If (InStr((Position + 1), Style, "]") > 0) Then Position = InStr((Position + 1), Style, "]")
      Case 92, 42
        Position = (Position + 1)
      Case 48, 35
        FormatKind = KIND_NUMBER
        Exit Function
      Case 64, 38, 60, 62, 33
        FormatKind = KIND_TEXT
        Exit Function
      Case 67, 99, 68, 100, 87, 119, 77, 109, 81, 113, 89, 121, 72, 104, 78, 110, 83, 115
        FormatKind = KIND_DATE
        Exit Function
      Case 84, 116
        If FormatWordAt(Style, Position, "ttttt") Then
          FormatKind = KIND_DATE
          Exit Function
        End If
      Case 65, 97
        If (FormatAmPmLength(Style, Position) > 0) Then
          FormatKind = KIND_DATE
          Exit Function
        End If
    End Select
    Position = (Position + 1)
  Loop
  FormatKind = KIND_NUMBER
End Function

'Returns how many characters an AM/PM part of a date format has at Position (AM/PM 5, AMPM 4, A/P 3, in either
'case), 0 when there is none. Without memory: error 7 (FormatWordAt's, which goes up).
Private Function FormatAmPmLength(Style As String, ByVal Position As Long) As Long
  If FormatWordAt(Style, Position, "am/pm") Then
    FormatAmPmLength = 5
  ElseIf FormatWordAt(Style, Position, "ampm") Then
    FormatAmPmLength = 4
  ElseIf FormatWordAt(Style, Position, "a/p") Then
    FormatAmPmLength = 3
  End If
End Function

'Tells whether a format has Word (in lower case) at Position, its letters A to Z in either case. Reads the
'characters one at a time (Mid$); without memory: error 7, which goes up (a test that failed must not count).
Private Function FormatWordAt(Style As String, ByVal Position As Long, Word As String) As Boolean
  Dim Index As Long
  Dim Code As Long

  If (((Position + Len(Word)) - 1) > Len(Style)) Then Exit Function
  For Index = 1 To Len(Word)
    Code = AscW(Mid$(Style, ((Position + Index) - 1), 1))
    If ((Code >= 65) And (Code <= 90)) Then Code = (Code + 32)
    If (Code <> AscW(Mid$(Word, Index, 1))) Then Exit Function
  Next Index
  FormatWordAt = True
End Function

'Splits a format into its sections at each ";" outside quotes and not after \ or *: Sections(0) to (Count - 1),
'at most four (VB6 does not use more).
Private Sub FormatSections(Style As String, Sections() As String, ByRef Count As Long)
  Dim Position As Long
  Dim Length As Long
  Dim Start As Long
  Dim Code As Long

  On Error GoTo Failed
  Length = Len(Style)
  Start = 1
  Count = 0
  Position = 1
  Do While (Position <= Length)
    Code = AscW(Mid$(Style, Position, 1))
    If (Code = 34) Then
      Position = InStr((Position + 1), Style, """")
      If (Position = 0) Then Position = Length
    ElseIf ((Code = 92) Or (Code = 42)) Then
      Position = (Position + 1)
    ElseIf (Code = 59) Then
      Sections(Count) = Mid$(Style, Start, (Position - Start))
      Count = (Count + 1)
      Start = (Position + 1)
      If (Count = 4) Then Exit Sub
    End If
    Position = (Position + 1)
  Loop
  Sections(Count) = Mid$(Style, Start)
  Count = (Count + 1)
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Reads a value as a number for a number format: returns VALUE_NUMBER and gives its decimal digits (Digits
'without zeros at either end, "" for zero; the value is 0.Digits times 10 ^ Point) and its sign; VALUE_NONE for
'Empty and Null; VALUE_TEXT and the text itself for text that is no number nor a date. A Double has 15
'significant digits, a Single 7 (as CStr writes them: VB6 formats that decimal form, so 2.675 is 2.68 with two
'decimals), a Currency its four decimals, a Decimal all its digits, a Boolean is -1 or 0, a Date its number; text is read by the PC's
'regional settings (FormatReadNumber), or as a date.
Private Function FormatDigits(Value As Variant, ByRef Digits As String, ByRef Point As Long, ByRef Negative As Boolean, ByRef Text As String, ByRef Fault As Long) As Long
  Dim Whole As LongLong
  Dim Wide As Long128
  Dim Small As Single
  Dim Number As Double
  Dim Money As Currency
  Dim Shown As String

  On Error GoTo Failed
  FormatDigits = VALUE_NUMBER
  Select Case VarType(Value)
    Case 0, 1
      FormatDigits = VALUE_NONE
    Case 2, 3, 17, 20
      Whole = Value
      FormatDigitsOfText CStr(Whole), Digits, Point, Negative
    Case 128
      Wide = Value
      FormatDigitsOfText CStr(Wide), Digits, Point, Negative
    Case 14
      'A Decimal: all its digits, as CStr writes them (VB6 formats them exactly, measured 2026-12-19).
      Shown = CStr(Value)
      FormatDigitsOfText Shown, Digits, Point, Negative
    Case 4
      Small = Value
      FormatDigitsOfText CStr(Small), Digits, Point, Negative
    Case 5, 7
      Number = Value
      If Not StringDoubleDigits(Number, Digits, Point, Negative) Then FormatDigitsOfText CStr(Number), Digits, Point, Negative
    Case 6
      Money = Value
      FormatDigitsOfText CStr(Money), Digits, Point, Negative
    Case 11
      If Value Then
        FormatDigitsOfText "-1", Digits, Point, Negative
      Else
        FormatDigitsOfText "0", Digits, Point, Negative
      End If
    Case 8
      Text = Value
      If FormatReadNumber(Text, True, Number) Then
        FormatDigitsOfText CStr(Number), Digits, Point, Negative
      ElseIf DateTextValue(Text, Number) Then
        FormatDigitsOfText CStr(Number), Digits, Point, Negative
      Else
        FormatDigits = VALUE_TEXT
      End If
    Case 9
      Fault = FormatObjectFault(Value)
      FormatDigits = VALUE_NONE
    Case Else
      Fault = 13
      FormatDigits = VALUE_NONE
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Reads a number's text as CStr writes it ("-1234.5", "1.5E-07") into its digits, point and sign (FormatDigits).
Private Sub FormatDigitsOfText(Text As String, ByRef Digits As String, ByRef Point As Long, ByRef Negative As Boolean)
  Dim Position As Long
  Dim Length As Long
  Dim Code As Long
  Dim Power As Long
  Dim PowerNegative As Boolean
  Dim Start As Long
  Dim Before As Long
  Dim Zeros As Long
  Dim Last As Long

  On Error GoTo Failed
  Point = 0
  Negative = False
  Length = Len(Text)
  Start = 1
  If (Left$(Text, 1) = "-") Then
    Negative = True
    Start = 2
  End If
  'The digits up to an exponent, without the point (Before: how many stand before it).
  Before = -1
  Position = Start
  Do While (Position <= Length)
    Code = AscW(Mid$(Text, Position, 1))
    If (Code = 46) Then
      Before = (Position - Start)
    ElseIf ((Code = 69) Or (Code = 101)) Then
      Exit Do
    End If
    Position = (Position + 1)
  Loop
  Digits = Mid$(Text, Start, (Position - Start))
  If (Before < 0) Then
    Before = Len(Digits)
  Else
    Digits = Replace(Digits, ".", "")
  End If
  If (Position <= Length) Then
    Position = (Position + 1)
    If (Mid$(Text, Position, 1) = "-") Then
      PowerNegative = True
      Position = (Position + 1)
    ElseIf (Mid$(Text, Position, 1) = "+") Then
      Position = (Position + 1)
    End If
    Do While (Position <= Length)
      Power = ((Power * 10) + (AscW(Mid$(Text, Position, 1)) - 48))
      Position = (Position + 1)
    Loop
    If PowerNegative Then Power = -Power
  End If
  'Zeros in front move the first digit right; zeros at the end are left out.
  Length = Len(Digits)
  Do While (Zeros < Length)
    If (AscW(Mid$(Digits, (Zeros + 1), 1)) <> 48) Then Exit Do
    Zeros = (Zeros + 1)
  Loop
  Last = Length
  Do While (Last > Zeros)
    If (AscW(Mid$(Digits, Last, 1)) <> 48) Then Exit Do
    Last = (Last - 1)
  Loop
  If (Last = Zeros) Then
    Digits = ""
    Point = 0
    Negative = False
  Else
    If ((Zeros > 0) Or (Last < Length)) Then Digits = Mid$(Digits, (Zeros + 1), (Last - Zeros))
    Point = ((Before - Zeros) + Power)
  End If
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Reads text as a number by the PC's regional settings, as VB6's Format does (measured 2026-12-13 on a Danish
'PC): spaces around; "True" and "False" when Words (a number format and "General Number" read them, Format
'without one keeps them as text); &H and &O numbers; a sign in front or behind, or parentheses (both
'negative); the currency symbol in front or behind; digits with the thousands separator among them ("1.234,5",
'and "12.5" is 125 on a Danish PC), the decimal separator, an exponent ("1e3"). Returns True and gives the
'number, or False when the text is no number.
Private Function FormatReadNumber(ByVal Text As String, ByVal Words As Boolean, ByRef Number As Double) As Boolean
  Dim Folded As String
  Dim Position As Long
  Dim Length As Long
  Dim Code As Long
  Dim Sign As Long
  Dim Bracket As Boolean
  Dim Closed As Boolean
  Dim HadMoney As Boolean
  Dim Whole As String
  Dim Fraction As String
  Dim Power As String

  On Error GoTo Failed
  Text = Trim$(Text)
  Length = Len(Text)
  If (Length = 0) Then Exit Function
  Folded = LCase$(Text)
  If (Words And (Folded = "true")) Then
    Number = -1
    FormatReadNumber = True
    Exit Function
  End If
  If (Words And (Folded = "false")) Then
    Number = 0
    FormatReadNumber = True
    Exit Function
  End If
  If ((Left$(Folded, 2) = "&h") Or (Left$(Folded, 2) = "&o")) Then
    If StringIsNumber(Text) Then
      Number = Val(Text)
      FormatReadNumber = True
    End If
    Exit Function
  End If
  Position = 1
  'Before the digits: spaces, the currency symbol, a sign or an opening parenthesis.
  Do
    Do While (Mid$(Text, Position, 1) = " ")
      Position = (Position + 1)
    Loop
    If (Position > Length) Then Exit Function
    Code = AscW(Mid$(Text, Position, 1))
    If ((Len(MoneySymbol) > 0) And Not HadMoney And (Mid$(Text, Position, Len(MoneySymbol)) = MoneySymbol)) Then
      HadMoney = True
      Position = (Position + Len(MoneySymbol))
    ElseIf ((Code = 40) And Not Bracket And (Sign = 0)) Then
      Bracket = True
      Position = (Position + 1)
    ElseIf (((Code = 45) Or (Code = 43)) And (Sign = 0) And Not Bracket) Then
      If (Code = 45) Then Sign = -1 Else Sign = 1
      Position = (Position + 1)
    Else
      Exit Do
    End If
  Loop
  'The digits, with thousands separators among them, then the decimal separator and more digits.
  Do While (Position <= Length)
    Code = AscW(Mid$(Text, Position, 1))
    If ((Code >= 48) And (Code <= 57)) Then
      Whole = Whole & ChrW$(Code)
      Position = (Position + 1)
    ElseIf ((Len(Whole) > 0) And (Len(GroupMark) > 0) And (GroupMark <> DecimalMark) And (Mid$(Text, Position, Len(GroupMark)) = GroupMark)) Then
      Position = (Position + Len(GroupMark))
    Else
      Exit Do
    End If
  Loop
  If (Mid$(Text, Position, Len(DecimalMark)) = DecimalMark) Then
    Position = (Position + Len(DecimalMark))
    Do While (Position <= Length)
      Code = AscW(Mid$(Text, Position, 1))
      If ((Code < 48) Or (Code > 57)) Then Exit Do
      Fraction = Fraction & ChrW$(Code)
      Position = (Position + 1)
    Loop
  End If
  If ((Len(Whole) = 0) And (Len(Fraction) = 0)) Then Exit Function
  Code = AscW(Mid$(Text & " ", Position, 1))
  If ((Code = 69) Or (Code = 101)) Then
    Power = "E"
    Position = (Position + 1)
    Code = AscW(Mid$(Text & " ", Position, 1))
    If ((Code = 45) Or (Code = 43)) Then
      Power = Power & ChrW$(Code)
      Position = (Position + 1)
    End If
    Code = AscW(Mid$(Text & " ", Position, 1))
    If ((Code < 48) Or (Code > 57)) Then Exit Function
    Do While (Position <= Length)
      Code = AscW(Mid$(Text, Position, 1))
      If ((Code < 48) Or (Code > 57)) Then Exit Do
      Power = Power & ChrW$(Code)
      Position = (Position + 1)
    Loop
  End If
  'After the digits: spaces, the currency symbol, a sign or the closing parenthesis.
  Do
    Do While (Mid$(Text, Position, 1) = " ")
      Position = (Position + 1)
    Loop
    If (Position > Length) Then Exit Do
    Code = AscW(Mid$(Text, Position, 1))
    If ((Len(MoneySymbol) > 0) And Not HadMoney And (Mid$(Text, Position, Len(MoneySymbol)) = MoneySymbol)) Then
      HadMoney = True
      Position = (Position + Len(MoneySymbol))
    ElseIf ((Code = 41) And Bracket And Not Closed) Then
      Closed = True
      Position = (Position + 1)
    ElseIf (((Code = 45) Or (Code = 43)) And (Sign = 0) And Not Bracket) Then
      If (Code = 45) Then Sign = -1 Else Sign = 1
      Position = (Position + 1)
    Else
      Exit Function
    End If
  Loop
  If (Bracket And Not Closed) Then Exit Function
  Whole = "0" & Whole
  If (Len(Fraction) > 0) Then Whole = Whole & "." & Fraction
  'Beyond a Double ("1e999") it is no number: Format gives the text as it is (VB6, measured 2026-12-16).
  If Not StringIsNumber((Whole & Power)) Then Exit Function
  Number = Val((Whole & Power))
  If ((Sign = -1) Or Bracket) Then Number = -Number
  FormatReadNumber = True
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Rounds a number's digits to Decimals places after the point, halves away from zero, on its decimal digits (VB6:
'2.675 with two decimals is 2.68). A number that rounds to zero gets the Digits "".
Private Sub FormatRound(ByRef Digits As String, ByRef Point As Long, ByVal Decimals As Long)
  Dim Keep As Long
  Dim Index As Long
  Dim Up As Boolean

  On Error GoTo Failed
  Keep = (Point + Decimals)
  If (Keep >= Len(Digits)) Then Exit Sub
  If (Keep < 0) Then
    Digits = ""
    Point = 0
    Exit Sub
  End If
  Up = (AscW(Mid$(Digits, (Keep + 1), 1)) >= 53)
  Digits = Left$(Digits, Keep)
  If Up Then
    Index = Keep
    Do While (Index >= 1)
      If (Mid$(Digits, Index, 1) <> "9") Then Exit Do
      Index = (Index - 1)
    Loop
    If (Index = 0) Then
      Digits = "1"
      Point = (Point + 1)
    Else
      Digits = Left$(Digits, (Index - 1)) & ChrW$((AscW(Mid$(Digits, Index, 1)) + 1))
    End If
  End If
  Do While (Right$(Digits, 1) = "0")
    Digits = Left$(Digits, (Len(Digits) - 1))
  Loop
  If (Len(Digits) = 0) Then Point = 0
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Returns the digit at a place of a number's digits (1 the first), "0" outside them.
Private Function FormatDigitAt(Digits As String, ByVal Place As Long) As String
  On Error GoTo Failed
  If ((Place < 1) Or (Place > Len(Digits))) Then
    FormatDigitAt = "0"
  Else
    FormatDigitAt = Mid$(Digits, Place, 1)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Tells whether a thousands separator goes before the last Count digits of a whole number, by a grouping as
'Windows writes it: sizes from the right split by ";", a 0 at the end repeating the last ("3;0" every three
'digits, "3;2;0" three, then every two, "3" only the first three).
Private Function FormatGroupAt(Sizes As String, ByVal Count As Long) As Boolean
  Dim Position As Long
  Dim Length As Long
  Dim Code As Long
  Dim Size As Long
  Dim Total As Long
  Dim Last As Long

  Length = Len(Sizes)
  Position = 1
  Do While (Position <= Length)
    Size = 0
    Do While (Position <= Length)
      Code = AscW(Mid$(Sizes, Position, 1))
      If ((Code < 48) Or (Code > 57)) Then Exit Do
      Size = ((Size * 10) + (Code - 48))
      Position = (Position + 1)
    Loop
    Position = (Position + 1)
    If (Size = 0) Then
      If (Last > 0) Then FormatGroupAt = ((Count > Total) And (((Count - Total) Mod Last) = 0))
      Exit Function
    End If
    Total = (Total + Size)
    Last = Size
    If (Count = Total) Then
      FormatGroupAt = True
      Exit Function
    End If
    If (Count < Total) Then Exit Function
  Loop
End Function

'Returns whole digits with thousands separators (Mark) by a grouping (FormatGroupAt).
Private Function FormatGrouped(ByVal Whole As String, ByVal Mark As String, ByVal Sizes As String) As String
  Dim Index As Long
  Dim Length As Long

  On Error GoTo Failed
  Length = Len(Whole)
  For Index = 1 To Length
    FormatGrouped = FormatGrouped & Mid$(Whole, Index, 1)
    If (Index < Length) Then
      If FormatGroupAt(Sizes, (Length - Index)) Then FormatGrouped = FormatGrouped & Mark
    End If
  Next Index
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the whole part of a number's digits ("" for less than 1).
Private Function FormatWholeDigits(Digits As String, ByVal Point As Long) As String
  On Error GoTo Failed
  If (Point <= 0) Then Exit Function
  If (Point <= Len(Digits)) Then
    FormatWholeDigits = Left$(Digits, Point)
  Else
    FormatWholeDigits = Digits & String$((Point - Len(Digits)), "0")
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a value by a number format (its own characters): the section for its sign, rounded by that section;
'a number that rounds to zero uses the zero section (or the first) without its sign. VB6's rules, measured
'2026-12-13: the 2nd section is for negative numbers without the minus, the 3rd for zero, the 4th for Null and
'Empty (without it they give ""); an empty 2nd or 3rd section is the 1st, an empty 1st gives "". Text that is
'no number is returned as it is.
Private Function FormatNumberValue(Value As Variant, Style As String, ByRef Fault As Long) As String
  Dim Digits As String
  Dim Point As Long
  Dim Negative As Boolean
  Dim Text As String
  Dim Sections(0 To 3) As String
  Dim Count As Long
  Dim Index As Long
  Dim Minus As Boolean
  Dim Zero As Boolean
  Dim Bare As Boolean

  On Error GoTo Failed
  Select Case FormatDigits(Value, Digits, Point, Negative, Text, Fault)
    Case VALUE_TEXT
      FormatNumberValue = Text
      Exit Function
    Case VALUE_NONE
      If (Fault <> 0) Then Exit Function
      FormatSections Style, Sections, Count
      If (Count = 4) Then FormatNumberValue = FormatNumberSection(Sections(3), "", 0, Zero, Bare)
      Exit Function
  End Select
  FormatSections Style, Sections, Count
  Minus = Negative
  If (Len(Digits) = 0) Then
    If (Count >= 3) Then
      If (Len(Sections(2)) > 0) Then Index = 2
    End If
  ElseIf (Negative And (Count >= 2)) Then
    If (Len(Sections(1)) > 0) Then
      Index = 1
      Minus = False
    End If
  End If
  If (Len(Sections(Index)) = 0) Then Exit Function
  FormatNumberValue = FormatNumberSection(Sections(Index), Digits, Point, Zero, Bare)
  If (Zero And (Len(Digits) > 0)) Then
    Index = 0
    If (Count >= 3) Then
      If (Len(Sections(2)) > 0) Then Index = 2
    End If
    Minus = False
    If (Len(Sections(Index)) = 0) Then
      FormatNumberValue = ""
      Exit Function
    End If
    FormatNumberValue = FormatNumberSection(Sections(Index), "", 0, Zero, Bare)
  End If
  If (Minus And Not Bare) Then FormatNumberValue = "-" & FormatNumberValue
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a number (its digits and point, without sign) by one section of a number format; Zero tells whether it
'rounded to zero (only a section with digit places rounds), Bare whether the section has no parts at all ("*0",
'"\": VB6 then writes no minus either). The parts, as VB6 reads them (measured 2026-12-13):
'0 a digit or 0, # a digit or nothing; the first . the decimal separator (a later one is a literal .); a , after a
'digit place turns on the PC's thousands separators when a whole-number digit place follows, else divides by
'1000 (a , before the first digit place is a literal ,, one after the point does nothing); each % after a digit
'place multiplies by 100 and is written (one before is a literal %); E+ E- e+ e- an exponent (+ always writes
'its sign, - only a minus), followed by its digit places; an E at the end right after a digit place vanishes,
'another is a literal; "text" and \x literals, *x vanishes, a \ at the end too, a [part] in brackets too
'("[Red]0" is 0); any other character is a literal. The whole digits fill the whole-number places from the right, the first place takes those left over,
'so literals between places stay where they are ("0-0-0" on 1234567 is 12345-6-7); decimal # places at the end
'drop their zeros.
Private Function FormatNumberSection(Section As String, Digits As String, ByVal Point As Long, ByRef Zero As Boolean, ByRef Bare As Boolean) As String
  Dim Count As Long
  Dim Index As Long
  Dim Length As Long
  Dim Keep As Long
  Dim Up As Boolean
  Dim Place As Long
  Dim Last As Long
  Dim Total As Long
  Dim Code As Long
  Dim WholeCount As Long
  Dim DecimalCount As Long
  Dim PointAt As Long
  Dim Bound As Long
  Dim Inner As Long

  On Error GoTo Failed
  Zero = False
  If Not CacheReady Then
    FormatParseSection Section
  ElseIf (Section <> CacheSection) Then
    FormatParseSection Section
  End If
  Count = CacheCount
  Bare = (Count = 0)
  Length = Len(Digits)
  If (Length > 0) Then Point = (Point + CacheShift)
  If CacheHasExponent Then
    FormatNumberSection = FormatNumberSectionPower(Digits, Point)
    Exit Function
  End If
  WholeCount = CacheWholeCount
  DecimalCount = CacheDecimalCount
  PointAt = CachePointAt
  If ((Length + 2) > DigitCapacity) Then
    DigitCapacity = -1
    ReDim DigitList(0 To (Length + 34))
    DigitCapacity = (Length + 34)
  End If
  For Index = 1 To Length
    DigitList(Index) = (AscW(Mid$(Digits, Index, 1)) - 48)
  Next Index
  'Rounded to the decimal places (FormatRound), on the digits.
  If (((WholeCount + DecimalCount) > 0) And (Length > 0)) Then
    Keep = (Point + DecimalCount)
    If (Keep < Length) Then
      If (Keep < 0) Then
        Length = 0
        Point = 0
      Else
        Up = (DigitList(Keep + 1) >= 5)
        Length = Keep
        If Up Then
          Index = Keep
          Do While (Index >= 1)
            If (DigitList(Index) <> 9) Then Exit Do
            Index = (Index - 1)
          Loop
          If (Index = 0) Then
            DigitList(1) = 1
            Length = 1
            Point = (Point + 1)
          Else
            DigitList(Index) = (DigitList(Index) + 1)
            Length = Index
          End If
        End If
        Do While (Length > 0)
          If (DigitList(Length) <> 0) Then Exit Do
          Length = (Length - 1)
        Loop
        If (Length = 0) Then Point = 0
      End If
    End If
    Zero = (Length = 0)
  End If
  'The whole digits (FormatWholeDigits): Last of them, zeros past the digits.
  Last = 0
  If (Point > 0) Then Last = Point
  If ((Count + 1) > PlaceCapacity) Then
    PlaceCapacity = -1
    ReDim PlaceShown(0 To (Count + 33))
    ReDim PlaceFrom(0 To (Count + 33))
    PlaceCapacity = (Count + 33)
  End If
  'Whole places from the right: PlaceShown how many digits, PlaceFrom the first (0: a "0" of a 0 place).
  Place = 0
  For Index = (PointAt - 1) To 0 Step -1
    Select Case CacheParts(Index)
      Case PART_ZERO, PART_DIGIT
        Place = (Place + 1)
        If (Place <= Last) Then
          PlaceFrom(Index) = ((Last - Place) + 1)
          PlaceShown(Index) = 1
        ElseIf (CacheParts(Index) = PART_ZERO) Then
          PlaceFrom(Index) = 0
          PlaceShown(Index) = 1
        Else
          PlaceShown(Index) = 0
        End If
        If ((Place = WholeCount) And (Last > WholeCount)) Then
          PlaceFrom(Index) = 1
          PlaceShown(Index) = ((Last - WholeCount) + 1)
        End If
        Total = (Total + PlaceShown(Index))
    End Select
  Next Index
  If ((WholeCount = 0) And (DecimalCount > 0)) Then Total = Last
  'Decimal places: PlaceFrom the digit.
  Place = 0
  For Index = (PointAt + 1) To (Count - 1)
    Select Case CacheParts(Index)
      Case PART_ZERO, PART_DIGIT
        Place = (Place + 1)
        Keep = (Point + Place)
        PlaceShown(Index) = 1
        If ((Keep < 1) Or (Keep > Length)) Then PlaceFrom(Index) = 0 Else PlaceFrom(Index) = DigitList(Keep)
    End Select
  Next Index
  'Decimal # places at the end drop their zeros (FormatDropZeros).
  For Index = (Count - 1) To (PointAt + 1) Step -1
    If (CacheParts(Index) = PART_DIGIT) Then
      If (PlaceFrom(Index) <> 0) Then Exit For
      PlaceShown(Index) = 0
    ElseIf (CacheParts(Index) = PART_ZERO) Then
      Exit For
    End If
  Next Index
  'Room for every character it can write: the texts, % signs, the point, decimals, whole digits with separators.
  Bound = ((((CacheTextLength + CachePercentCount) + Len(DecimalMark)) + DecimalCount) + (((Last + WholeCount) + 1) * (1 + Len(GroupMark))) + 8)
  If (Bound > OutCapacity) Then
    OutCapacity = -1
    ReDim OutBuffer(0 To (Bound + 64))
    FormatOutMeasure
  End If
  OutLength = 0
  For Index = 0 To (Count - 1)
    Select Case CacheParts(Index)
      Case PART_TEXT
        FormatOut CacheTexts(Index)
      Case PART_ZERO, PART_DIGIT
        If (Index < PointAt) Then
          For Inner = 0 To (PlaceShown(Index) - 1)
            If (PlaceFrom(Index) = 0) Then
              Code = 48
            ElseIf ((PlaceFrom(Index) + Inner) <= Length) Then
              Code = (48 + DigitList(PlaceFrom(Index) + Inner))
            Else
              Code = 48
            End If
            OutBuffer(OutLength) = Code
            OutLength = (OutLength + 1)
            Total = (Total - 1)
            If CacheGrouping Then
              If (Total > 0) Then
                If FormatGroupMarkAt(Total) Then FormatOut GroupMark
              End If
            End If
          Next Inner
        ElseIf (PlaceShown(Index) > 0) Then
          OutBuffer(OutLength) = (48 + PlaceFrom(Index))
          OutLength = (OutLength + 1)
        End If
      Case PART_POINT
        If (WholeCount = 0) Then
          For Inner = 1 To Last
            If (Inner <= Length) Then Code = (48 + DigitList(Inner)) Else Code = 48
            OutBuffer(OutLength) = Code
            OutLength = (OutLength + 1)
            Total = (Total - 1)
            If CacheGrouping Then
              If (Total > 0) Then
                If FormatGroupMarkAt(Total) Then FormatOut GroupMark
              End If
            End If
          Next Inner
        End If
        FormatOut DecimalMark
      Case PART_PERCENT
        OutBuffer(OutLength) = 37
        OutLength = (OutLength + 1)
    End Select
  Next Index
  FormatNumberSection = FormatOutString()
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Writes a text's characters into OutBuffer.
Private Sub FormatOut(Text As String)
  'Resume Next: a character past the room (no memory) is counted, not stored; FormatOutString raises 7.
  On Error Resume Next
  Dim Index As Long
  Dim Code As Long

  FormatOutRoom Len(Text)
  For Index = 1 To Len(Text)
    Code = AscW(Mid$(Text, Index, 1))
    If (Code > 32767) Then Code = (Code - 65536)
    OutBuffer(OutLength) = Code
    OutLength = (OutLength + 1)
  Next Index
End Sub

'Reads the PC's grouping (GroupSizes, as FormatGroupAt reads it) into GroupList.
Private Sub FormatLoadGroups()
  Dim Position As Long
  Dim Length As Long
  Dim Code As Long
  Dim Size As Long

  Length = Len(GroupSizes)
  Position = 1
  GroupListCount = 0
  Do While ((Position <= Length) And (GroupListCount < 64))
    Size = 0
    Do While (Position <= Length)
      Code = AscW(Mid$(GroupSizes, Position, 1))
      If ((Code < 48) Or (Code > 57)) Then Exit Do
      Size = ((Size * 10) + (Code - 48))
      Position = (Position + 1)
    Loop
    Position = (Position + 1)
    GroupList(GroupListCount) = Size
    GroupListCount = (GroupListCount + 1)
  Loop
End Sub

'Tells whether the PC's thousands separator goes before the last Count whole digits (FormatGroupAt, on GroupList).
Private Function FormatGroupMarkAt(ByVal Count As Long) As Boolean
  Dim Size As Long
  Dim Total As Long
  Dim Last As Long
  Dim Index As Long

  For Index = 0 To (GroupListCount - 1)
    Size = GroupList(Index)
    If (Size = 0) Then
      If (Last > 0) Then FormatGroupMarkAt = ((Count > Total) And (((Count - Total) Mod Last) = 0))
      Exit Function
    End If
    Total = (Total + Size)
    Last = Size
    If (Count = Total) Then
      FormatGroupMarkAt = True
      Exit Function
    End If
    If (Count < Total) Then Exit Function
  Next Index
End Function

'Reads a number section into its parts, kept for the next call with it (CacheSection and the rest; CacheReady
'only when all of it was read).
Private Sub FormatParseSection(Section As String)
  Dim Count As Long
  Dim Length As Long
  Dim Position As Long
  Dim Code As Long
  Dim Index As Long
  Dim HasPoint As Boolean
  Dim HasExponent As Boolean
  Dim Seen As Boolean
  Dim Before As Long
  Dim Later As Boolean

  On Error GoTo Failed
  CacheReady = False
  Length = Len(Section)
  ReDim CacheParts(0 To (Length + 1))
  ReDim CacheTexts(0 To (Length + 1))
  CacheWholeCount = 0
  CacheDecimalCount = 0
  CachePowerCount = 0
  CacheGrouping = False
  CacheShift = 0
  CacheTextLength = 0
  CachePercentCount = 0
  Position = 1
  Do While (Position <= Length)
    Code = AscW(Mid$(Section, Position, 1))
    Select Case Code
      Case 34
        Index = InStr((Position + 1), Section, """")
        If (Index = 0) Then Index = (Length + 1)
        CacheParts(Count) = PART_TEXT
        CacheTexts(Count) = Mid$(Section, (Position + 1), ((Index - Position) - 1))
        Count = (Count + 1)
        Position = Index
      Case 92
        If (Position < Length) Then
          CacheParts(Count) = PART_TEXT
          CacheTexts(Count) = Mid$(Section, (Position + 1), 1)
          Count = (Count + 1)
        End If
        Position = (Position + 1)
      Case 91
        Index = InStr((Position + 1), Section, "]")
        If (Index = 0) Then
          CacheParts(Count) = PART_TEXT
          CacheTexts(Count) = Mid$(Section, Position, 1)
          Count = (Count + 1)
        Else
          Position = Index
        End If
      Case 42
        Position = (Position + 1)
      Case 48, 35
        If HasExponent Then
          CacheParts(Count) = PART_POWER
        ElseIf (Code = 48) Then
          CacheParts(Count) = PART_ZERO
        Else
          CacheParts(Count) = PART_DIGIT
        End If
        Count = (Count + 1)
        Seen = True
      Case 46
        If (HasPoint Or HasExponent) Then
          CacheParts(Count) = PART_TEXT
          CacheTexts(Count) = "."
        Else
          CacheParts(Count) = PART_POINT
          HasPoint = True
        End If
        Count = (Count + 1)
      Case 44
        If Not (HasPoint Or HasExponent) Then
          If Seen Then
            CacheParts(Count) = PART_COMMA
          Else
            CacheParts(Count) = PART_TEXT
            CacheTexts(Count) = ","
          End If
          Count = (Count + 1)
        End If
      Case 37
        If Seen Then
          CacheParts(Count) = PART_PERCENT
        Else
          CacheParts(Count) = PART_TEXT
          CacheTexts(Count) = "%"
        End If
        Count = (Count + 1)
      Case 69, 101
        Before = 0
        If (Position > 1) Then Before = AscW(Mid$(Section, (Position - 1), 1))
        If (Not HasExponent And ((Mid$(Section, (Position + 1), 1) = "+") Or (Mid$(Section, (Position + 1), 1) = "-"))) Then
          CacheParts(Count) = PART_EXPONENT
          CacheTexts(Count) = Mid$(Section, Position, 2)
          Count = (Count + 1)
          HasExponent = True
          Position = (Position + 1)
        ElseIf ((Position = Length) And ((Before = 48) Or (Before = 35))) Then
          'An E at the end after a digit place vanishes (VB6: "0E" on 1 is 1).
        Else
          CacheParts(Count) = PART_TEXT
          CacheTexts(Count) = Mid$(Section, Position, 1)
          Count = (Count + 1)
        End If
      Case Else
        CacheParts(Count) = PART_TEXT
        CacheTexts(Count) = Mid$(Section, Position, 1)
        Count = (Count + 1)
    End Select
    Position = (Position + 1)
  Loop
  CacheCount = Count
  CacheHasExponent = HasExponent
  CachePointAt = Count
  CacheExponentAt = Count
  For Index = (Count - 1) To 0 Step -1
    If (CacheParts(Index) = PART_EXPONENT) Then CacheExponentAt = Index
    If ((CacheParts(Index) = PART_POINT) Or (CacheParts(Index) = PART_EXPONENT)) Then CachePointAt = Index
  Next Index
  For Index = (Count - 1) To 0 Step -1
    Select Case CacheParts(Index)
      Case PART_ZERO, PART_DIGIT
        If (Index < CachePointAt) Then
          CacheWholeCount = (CacheWholeCount + 1)
          Later = True
        Else
          CacheDecimalCount = (CacheDecimalCount + 1)
        End If
      Case PART_POWER
        CachePowerCount = (CachePowerCount + 1)
      Case PART_PERCENT
        CacheShift = (CacheShift + 2)
        CachePercentCount = (CachePercentCount + 1)
      Case PART_COMMA
        If Later Then
          CacheGrouping = True
        Else
          CacheShift = (CacheShift - 3)
        End If
      Case PART_TEXT
        CacheTextLength = (CacheTextLength + Len(CacheTexts(Index)))
    End Select
  Next Index
  CacheSection = Section
  CacheReady = True
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Returns a number by a number section with an exponent (FormatNumberSection), on its parts read before; Point is
'already moved by % and dividing commas.
Private Function FormatNumberSectionPower(ByVal Digits As String, ByVal Point As Long) As String
  Dim Count As Long
  Dim Index As Long
  Dim ExponentAt As Long
  Dim PointAt As Long
  Dim WholeCount As Long
  Dim DecimalCount As Long
  Dim PowerCount As Long
  Dim Whole As String
  Dim Power As Long
  Dim Place As Long
  Dim Shown() As String
  Dim Result As String

  On Error GoTo Failed
  Count = CacheCount
  ExponentAt = CacheExponentAt
  PointAt = CachePointAt
  WholeCount = CacheWholeCount
  DecimalCount = CacheDecimalCount
  PowerCount = CachePowerCount
  ReDim Shown(0 To (Count + 1))
  'The exponent makes the whole-number places hold exactly that many digits.
  If (Len(Digits) > 0) Then
    Power = (Point - WholeCount)
    Point = WholeCount
    FormatRound Digits, Point, DecimalCount
    If (Point > WholeCount) Then
      Power = (Power + 1)
      Point = WholeCount
    End If
  End If
  Place = 0
  For Index = 0 To (Count - 1)
    Select Case CacheParts(Index)
      Case PART_ZERO, PART_DIGIT
        Place = (Place + 1)
        Shown(Index) = FormatDigitAt(Digits, Place)
    End Select
  Next Index
  FormatDropZeros CacheParts, Shown, ExponentAt, PointAt
  'The exponent's digits fill its places from the right as whole digits do (VB6: "0E+0E+0" on 1 is 1E+0E+0);
  'without places they follow the E.
  Whole = CStr(Abs(Power))
  Do While (Len(Whole) < PowerCount)
    Whole = "0" & Whole
  Loop
  Place = 0
  For Index = (Count - 1) To 0 Step -1
    If (CacheParts(Index) = PART_POWER) Then
      Place = (Place + 1)
      If (Place = PowerCount) Then
        Shown(Index) = Left$(Whole, ((Len(Whole) - Place) + 1))
      Else
        Shown(Index) = Mid$(Whole, ((Len(Whole) - Place) + 1), 1)
      End If
    End If
  Next Index
  For Index = 0 To (Count - 1)
    Select Case CacheParts(Index)
      Case PART_TEXT
        Result = Result & CacheTexts(Index)
      Case PART_ZERO, PART_DIGIT
        Result = Result & Shown(Index)
      Case PART_POINT
        Result = Result & DecimalMark
      Case PART_PERCENT
        Result = Result & "%"
      Case PART_EXPONENT
        Result = Result & Left$(CacheTexts(Index), 1)
        If (Power < 0) Then
          Result = Result & "-"
        ElseIf (Right$(CacheTexts(Index), 1) = "+") Then
          Result = Result & "+"
        End If
        If (PowerCount = 0) Then Result = Result & Whole
      Case PART_POWER
        Result = Result & Shown(Index)
    End Select
  Next Index
  FormatNumberSectionPower = Result
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Leaves out the zeros of decimal # places at the end (Shown: what each place writes; the decimal places are the
'parts after PointAt, the decimal point, and before Count, the exponent or the count of parts).
Private Sub FormatDropZeros(Parts() As Long, Shown() As String, ByVal Count As Long, ByVal PointAt As Long)
  Dim Index As Long

  For Index = (Count - 1) To (PointAt + 1) Step -1
    Select Case Parts(Index)
      Case PART_DIGIT
        If (Shown(Index) <> "0") Then Exit Sub
        Shown(Index) = ""
      Case PART_ZERO
        Exit Sub
      Case PART_EXPONENT
        Exit Sub
    End Select
  Next Index
End Sub

'Returns a value by the named format "Currency": the PC's currency format (its symbol, separators, grouping,
'count of decimals and the order of a positive and a negative amount). A negative amount that rounds to zero
'loses its sign (VB6, measured 2026-12-13).
Private Function FormatMoney(Value As Variant, ByRef Fault As Long) As String
  Dim Digits As String
  Dim Point As Long
  Dim Negative As Boolean
  Dim Text As String
  Dim Amount As String
  Dim Place As Long

  On Error GoTo Failed
  Select Case FormatDigits(Value, Digits, Point, Negative, Text, Fault)
    Case VALUE_TEXT
      FormatMoney = Text
      Exit Function
    Case VALUE_NONE
      Exit Function
  End Select
  FormatRound Digits, Point, MoneyDigits
  If (Len(Digits) = 0) Then Negative = False
  Amount = FormatWholeDigits(Digits, Point)
  If (Len(Amount) = 0) Then Amount = "0"
  Amount = FormatGrouped(Amount, MoneyGroupMark, MoneyGroupSizes)
  If (MoneyDigits > 0) Then
    Amount = Amount & MoneyMark
    For Place = 1 To MoneyDigits
      Amount = Amount & FormatDigitAt(Digits, (Point + Place))
    Next Place
  End If
  If Not Negative Then
    Select Case MoneyPositive
      Case 1
        FormatMoney = Amount & MoneySymbol
      Case 2
        FormatMoney = MoneySymbol & " " & Amount
      Case 3
        FormatMoney = Amount & " " & MoneySymbol
      Case Else
        FormatMoney = MoneySymbol & Amount
    End Select
    Exit Function
  End If
  Select Case MoneyNegative
    Case 0
      FormatMoney = "(" & MoneySymbol & Amount & ")"
    Case 2
      FormatMoney = MoneySymbol & "-" & Amount
    Case 3
      FormatMoney = MoneySymbol & Amount & "-"
    Case 4
      FormatMoney = "(" & Amount & MoneySymbol & ")"
    Case 5
      FormatMoney = "-" & Amount & MoneySymbol
    Case 6
      FormatMoney = Amount & "-" & MoneySymbol
    Case 7
      FormatMoney = Amount & MoneySymbol & "-"
    Case 8
      FormatMoney = "-" & Amount & " " & MoneySymbol
    Case 9
      FormatMoney = "-" & MoneySymbol & " " & Amount
    Case 10
      FormatMoney = Amount & " " & MoneySymbol & "-"
    Case 11
      FormatMoney = MoneySymbol & " " & Amount & "-"
    Case 12
      FormatMoney = MoneySymbol & " -" & Amount
    Case 13
      FormatMoney = Amount & "- " & MoneySymbol
    Case 14
      FormatMoney = "(" & MoneySymbol & " " & Amount & ")"
    Case 15
      FormatMoney = "(" & Amount & " " & MoneySymbol & ")"
    Case Else
      FormatMoney = "-" & MoneySymbol & Amount
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a value by "Yes/No", "True/False" or "On/Off": the first word for a number that is not zero, the second
'for zero (the words its callers pass: English on every system, owner 2026-12-21, where VB6 uses the PC's
'language). Text that is no number is returned as it
'is; Empty and Null give "".
Private Function FormatTruth(Value As Variant, ByVal Yes As String, ByVal No As String, ByRef Fault As Long) As String
  Dim Digits As String
  Dim Point As Long
  Dim Negative As Boolean
  Dim Text As String

  On Error GoTo Failed
  Select Case FormatDigits(Value, Digits, Point, Negative, Text, Fault)
    Case VALUE_TEXT
      FormatTruth = Text
    Case VALUE_NUMBER
      If (Len(Digits) = 0) Then FormatTruth = No Else FormatTruth = Yes
  End Select
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a value by a text format: a number, Boolean or Date is first written as without a format. The 1st
'section is for text that is not empty (an empty 1st section returns the text as it is), the 2nd for "", Null
'and Empty (without it they give "").
Private Function FormatTextValue(Value As Variant, Style As String, ByRef Fault As Long) As String
  Dim Text As String
  Dim Sections(0 To 3) As String
  Dim Count As Long

  On Error GoTo Failed
  Text = FormatPlain(Value, False, Fault)
  If (Fault <> 0) Then Exit Function
  FormatSections Style, Sections, Count
  If (Len(Text) = 0) Then
    If (Count >= 2) Then FormatTextValue = FormatTextSection(Sections(1), "")
  ElseIf (Len(Sections(0)) = 0) Then
    FormatTextValue = Text
  Else
    FormatTextValue = FormatTextSection(Sections(0), Text)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns text by one section of a text format, as VB6 does (measured 2026-12-13): @ a character or a space, & a
'character or nothing. The places are filled from the right: shorter text leaves the first places empty; longer
'text fills them from the left and the rest is written at the end. With ! they are filled from the left, empty
'places at the end, and longer text keeps only its last characters. < writes the result in lower case, > in
'upper case (both: neither). "text" and \x are literals, *x vanishes, any other character is a literal.
Private Function FormatTextSection(ByVal Section As String, ByVal Text As String) As String
  Dim Length As Long
  Dim Position As Long
  Dim Code As Long
  Dim Found As Long
  Dim Places As Long
  Dim FromLeft As Boolean
  Dim Lower As Boolean
  Dim Upper As Boolean
  Dim Blank As Long
  Dim Used As Long
  Dim Place As Long
  Dim Result As String
  Dim Count As Long
  Dim Index As Long

  On Error GoTo Failed
  Length = Len(Section)
  Position = 1
  Do While (Position <= Length)
    Code = AscW(Mid$(Section, Position, 1))
    Select Case Code
      Case 34
        Found = InStr((Position + 1), Section, """")
        If (Found = 0) Then Found = Length
        Position = Found
      Case 92, 42
        Position = (Position + 1)
      Case 64, 38
        Places = (Places + 1)
      Case 33
        FromLeft = True
      Case 60
        Lower = True
      Case 62
        Upper = True
    End Select
    Position = (Position + 1)
  Loop
  'Blank: how many places get no character, at the front (or at the end when FromLeft).
  If FromLeft Then
    If (Len(Text) > Places) Then Text = Right$(Text, Places)
  ElseIf (Len(Text) < Places) Then
    Blank = (Places - Len(Text))
  End If
  'Each character of the section writes at most one, into Result made at the section's length (T41: joining a
  'new String for each took 40% of Format "@@@@@@@@", measured 2026-12-17); then the text left over.
  Result = Space$(Length)
  Position = 1
  Do While (Position <= Length)
    Code = AscW(Mid$(Section, Position, 1))
    Select Case Code
      Case 34
        Found = InStr((Position + 1), Section, """")
        If (Found = 0) Then Found = (Length + 1)
        For Index = (Position + 1) To (Found - 1)
          FormatPutUnit Result, Count, AscW(Mid$(Section, Index, 1))
        Next Index
        Position = Found
      Case 92
        If (Position < Length) Then FormatPutUnit Result, Count, AscW(Mid$(Section, (Position + 1), 1))
        Position = (Position + 1)
      Case 42
        Position = (Position + 1)
      Case 64, 38
        Place = (Place + 1)
        If ((Place <= Blank) Or (Used >= Len(Text))) Then
          If (Code = 64) Then FormatPutUnit Result, Count, 32
        Else
          Used = (Used + 1)
          FormatPutUnit Result, Count, AscW(Mid$(Text, Used, 1))
        End If
      Case 33, 60, 62
      Case Else
        FormatPutUnit Result, Count, Code
    End Select
    Position = (Position + 1)
  Loop
  Result = Left$(Result, Count)
  If (Used < Len(Text)) Then Result = Result & Mid$(Text, (Used + 1))
  If (Lower And Not Upper) Then
    Result = LCase$(Result)
  ElseIf (Upper And Not Lower) Then
    Result = UCase$(Result)
  End If
  FormatTextSection = Result
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Writes one character (its code as AscW gives it) at place Count (from 0) of Text, which has room for it, and
'counts it (FormatTextSection).
Private Sub FormatPutUnit(ByRef Text As String, ByRef Count As Long, ByVal Unit As Long)
  'An Integer holds the codes from 32768 up as negative numbers (U+AC00 is -21504).
  If (Unit > 32767) Then Unit = (Unit - 65536)
  PokeInteger (StrPtr(Text) + (Count * 2)), Unit
  Count = (Count + 1)
End Sub

'Returns a value by a date format: a Date, a number as the Date it is, text that is a number or a date; other
'text is returned as it is; Empty and Null give "". Only the 1st section is used (VB6). A value outside the
'dates is error 6.
Private Function FormatDateValue(Value As Variant, Style As String, ByVal FirstDayOfWeek As Long, ByVal FirstWeekOfYear As Long, ByRef Fault As Long) As String
  Dim Number As Double
  Dim Text As String
  Dim Sections(0 To 3) As String
  Dim Count As Long

  On Error GoTo Failed
  Select Case VarType(Value)
    Case 0, 1
      Exit Function
    Case 2, 3, 4, 5, 6, 7, 11, 17, 20, 128
      Number = Value
    Case 8
      Text = Value
      If Not FormatReadNumber(Text, True, Number) Then
        If Not DateTextValue(Text, Number) Then
          FormatDateValue = Text
          Exit Function
        End If
      End If
    Case 9
      Fault = FormatObjectFault(Value)
      Exit Function
    Case Else
      Fault = 13
      Exit Function
  End Select
  'The first section and whether it has AM/PM, kept for the next call with this format.
  If ((Not DateCacheReady) Or (Style <> DateCacheStyle)) Then
    DateCacheReady = False
    FormatSections Style, Sections, Count
    DateCacheSection = Sections(0)
    DateCacheTwelve = FormatHasAmPm(DateCacheSection)
    DateCacheStyle = Style
    DateCacheReady = True
  End If
  FormatDateValue = FormatDateSection(DateCacheSection, Number, FirstDayOfWeek, FirstWeekOfYear, Fault)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Date as without a format (VB6: the PC's short date and long time; the date alone at midnight, the
'time alone on 1899-12-30).
Private Function FormatGeneralDate(ByVal Number As Double, ByRef Fault As Long) As String
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long

  On Error GoTo Failed
  If Not DateFields(Number, Days, Seconds, CalendarYear, CalendarMonth, CalendarDay) Then
    Fault = 6
    Exit Function
  End If
  FormatGeneralDate = FormatDateGeneralText(Days, Seconds, CalendarYear, CalendarMonth, CalendarDay)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the text of a Date without a format from its parts (FormatGeneralDate).
Private Function FormatDateGeneralText(ByVal Days As Long, ByVal Seconds As Long, ByVal CalendarYear As Long, ByVal CalendarMonth As Long, ByVal CalendarDay As Long) As String
  On Error GoTo Failed
  If (Days <> 0) Then FormatDateGeneralText = FormatWindowsDate(ShortDatePattern, Days, Seconds, CalendarYear, CalendarMonth, CalendarDay)
  If ((Seconds <> 0) Or (Days = 0)) Then
    If (Days <> 0) Then FormatDateGeneralText = FormatDateGeneralText & " "
    FormatDateGeneralText = FormatDateGeneralText & FormatWindowsDate(LongTimePattern, Days, Seconds, CalendarYear, CalendarMonth, CalendarDay)
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Date by one of Windows' date or time patterns (the PC's short date, long date and long time): d dd
'the day, ddd dddd its name; M MM the month, MMM MMMM its name; y yy the year in two digits, yyy and more in
'four; g the era (left out); H HH the hour, h hh in 12 hours; m mm the minute; s ss the second; t tt the AM/PM
'designator (t its first character); 'text' a literal ('' a quote); any other character is a literal.
Private Function FormatWindowsDate(Pattern As String, ByVal Days As Long, ByVal Seconds As Long, ByVal CalendarYear As Long, ByVal CalendarMonth As Long, ByVal CalendarDay As Long) As String
  Dim Length As Long
  Dim Position As Long
  Dim Code As Long
  Dim Mark As String
  Dim Run As Long
  Dim Found As Long
  Dim HourValue As Long
  Dim Result As String

  On Error GoTo Failed
  HourValue = (Seconds \ 3600)
  Length = Len(Pattern)
  Position = 1
  Do While (Position <= Length)
    Code = AscW(Mid$(Pattern, Position, 1))
    Run = 1
    Do While ((Position + Run) <= Length)
      If (AscW(Mid$(Pattern, (Position + Run), 1)) <> Code) Then Exit Do
      Run = (Run + 1)
    Loop
    Select Case Code
      Case 100   'd
        If (Run <= 2) Then
          Result = Result & FormatPadded(CalendarDay, Run)
        Else
          Result = Result & FormatDayName(Days, (Run = 3))
        End If
      Case 77   'M
        If (Run <= 2) Then
          Result = Result & FormatPadded(CalendarMonth, Run)
        Else
          Result = Result & PlatformMonthName(CalendarMonth, (Run = 3))
        End If
      Case 121   'y
        If (Run = 1) Then
          Result = Result & CStr((CalendarYear Mod 100))
        ElseIf (Run = 2) Then
          Result = Result & FormatPadded((CalendarYear Mod 100), 2)
        Else
          Result = Result & FormatPadded(CalendarYear, 4)
        End If
      Case 103   'g
      Case 72   'H
        Result = Result & FormatPadded(HourValue, Run)
      Case 104   'h
        Result = Result & FormatPadded(FormatTwelve(HourValue), Run)
      Case 109   'm
        Result = Result & FormatPadded(((Seconds \ 60) Mod 60), Run)
      Case 115   's
        Result = Result & FormatPadded((Seconds Mod 60), Run)
      Case 116   't
        If (HourValue < 12) Then Mark = MorningMark Else Mark = EveningMark
        If (Run = 1) Then Mark = Left$(Mark, 1)
        Result = Result & Mark
      Case 39   ''
        Run = 1
        Found = (Position + 1)
        Do While (Found <= Length)
          If (AscW(Mid$(Pattern, Found, 1)) = 39) Then
            If (Mid$(Pattern, (Found + 1), 1) <> "'") Then Exit Do
            Result = Result & "'"
            Found = (Found + 2)
          Else
            Result = Result & Mid$(Pattern, Found, 1)
            Found = (Found + 1)
          End If
        Loop
        Run = ((Found - Position) + 1)
      Case Else
        Result = Result & Mid$(Pattern, Position, Run)
    End Select
    Position = (Position + Run)
  Loop
  FormatWindowsDate = Result
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a whole number with zeros in front up to Count digits (at least as many as it has).
Private Function FormatPadded(ByVal Number As Long, ByVal Count As Long) As String
  On Error GoTo Failed
  FormatPadded = CStr(Number)
  Do While (Len(FormatPadded) < Count)
    FormatPadded = "0" & FormatPadded
  Loop
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns an hour of the day (0 to 23) on a 12-hour clock (1 to 12).
Private Function FormatTwelve(ByVal HourValue As Long) As Long
  FormatTwelve = (HourValue Mod 12)
  If (FormatTwelve = 0) Then FormatTwelve = 12
End Function

'Returns the name of a day's day of the week (Days: since 1899-12-30, a Saturday) in the PC's language, or its
'short form.
Private Function FormatDayName(ByVal Days As Long, ByVal Abbreviate As Boolean) As String
  Dim Monday As Long

  On Error GoTo Failed
  'Monday is 1 to Sunday 7 for Platform; day 0 is a Saturday (6).
  Monday = ((((Days + 5) Mod 7) + 7) Mod 7)
  FormatDayName = PlatformDayName((Monday + 1), Abbreviate)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns a Date (Number) by one section of a date format, as VB6 reads it (measured 2026-12-13); the letters in
'either case: c the date and time as without a format; d dd the day, ddd dddd the name of the day, ddddd the
'short date, dddddd the long date; w the day of the week and ww the week of the year (by FirstDayOfWeek and
'FirstWeekOfYear, as DatePart); m mm the month, or the minute right after an h or hh (literals between do not
'count), mmm mmmm the name of the month; q the quarter; y the day of the year, yy the year in two digits, yyyy
'in four; h hh the hour; n nn the minute; s ss the second; ttttt the long time; AM/PM A/P (lower case when
'written in lower case) and AMPM (the PC's designators) make the hours count to 12; / the PC's date separator,
': its time separator; longer runs split from the left (ddddddd is dddddd and d); "text" and \x literals, *x
'vanishes, any other character is a literal.
Private Function FormatDateSection(Section As String, ByVal Number As Double, ByVal FirstDayOfWeek As Long, ByVal FirstWeekOfYear As Long, ByRef Fault As Long) As String
  Dim Days As Long
  Dim Seconds As Long
  Dim CalendarYear As Long
  Dim CalendarMonth As Long
  Dim CalendarDay As Long
  Dim Twelve As Boolean
  Dim Length As Long
  Dim Position As Long
  Dim Code As Long
  Dim Folded As Long
  Dim Run As Long
  Dim Found As Long
  Dim Previous As Long
  Dim HourValue As Long
  Dim Moment As Date

  On Error GoTo Failed
  If Not DateFields(Number, Days, Seconds, CalendarYear, CalendarMonth, CalendarDay) Then
    Fault = 6
    Exit Function
  End If
  Moment = Number
  HourValue = (Seconds \ 3600)
  Length = Len(Section)
  Twelve = DateCacheTwelve
  'The result is written into OutBuffer (numbers as digits) and made a String once.
  OutLength = 0
  Position = 1
  Do While (Position <= Length)
    'The character's code, a letter in lower case (only letters A to Z mean something here).
    Code = AscW(Mid$(Section, Position, 1))
    Folded = Code
    If ((Code >= 65) And (Code <= 90)) Then Folded = (Code + 32)
    Run = FormatRunLength(Section, Position, Folded)
    Select Case Folded
      Case 34   '"
        Found = InStr((Position + 1), Section, """")
        If (Found = 0) Then Found = (Length + 1)
        FormatOutPart Section, (Position + 1), ((Found - Position) - 1)
        Run = ((Found - Position) + 1)
      Case 92   '\
        FormatOutPart Section, (Position + 1), 1
        Run = 2
      Case 42   '*
        Run = 2
      Case 47   '/
        FormatOut DateMark
        Run = 1
      Case 58   ':
        FormatOut TimeMark
        Run = 1
      Case 99   'c
        FormatOut FormatDateGeneralText(Days, Seconds, CalendarYear, CalendarMonth, CalendarDay)
        Run = 1
        Previous = Folded
      Case 100   'd
        If (Run > 6) Then Run = 6
        Select Case Run
          Case 1, 2
            FormatOutNumber CalendarDay, Run
          Case 3, 4
            FormatOut FormatDayName(Days, (Run = 3))
          Case 5
            FormatOut FormatWindowsDate(ShortDatePattern, Days, Seconds, CalendarYear, CalendarMonth, CalendarDay)
          Case 6
            FormatOut FormatWindowsDate(LongDatePattern, Days, Seconds, CalendarYear, CalendarMonth, CalendarDay)
        End Select
        Previous = Folded
      Case 119   'w
        If (Run > 2) Then Run = 2
        If (Run = 1) Then
          FormatOutNumber DatePart("w", Moment, FirstDayOfWeek, FirstWeekOfYear), 1
        Else
          FormatOutNumber DatePart("ww", Moment, FirstDayOfWeek, FirstWeekOfYear), 1
        End If
        Previous = Folded
      Case 109   'm
        If (Run > 4) Then Run = 4
        If ((Run <= 2) And (Previous = 104)) Then
          FormatOutNumber ((Seconds \ 60) Mod 60), Run
        ElseIf (Run <= 2) Then
          FormatOutNumber CalendarMonth, Run
        Else
          FormatOut PlatformMonthName(CalendarMonth, (Run = 3))
        End If
        Previous = Folded
      Case 113   'q
        Run = 1
        FormatOutNumber (((CalendarMonth - 1) \ 3) + 1), 1
        Previous = Folded
      Case 121   'y
        If (Run >= 4) Then
          Run = 4
          FormatOutNumber CalendarYear, 4
        ElseIf (Run >= 2) Then
          Run = 2
          FormatOutNumber (CalendarYear Mod 100), 2
        Else
          FormatOutNumber DatePart("y", Moment, FirstDayOfWeek, FirstWeekOfYear), 1
        End If
        Previous = Folded
      Case 104   'h
        If (Run > 2) Then Run = 2
        If Twelve Then
          FormatOutNumber FormatTwelve(HourValue), Run
        Else
          FormatOutNumber HourValue, Run
        End If
        Previous = Folded
      Case 110   'n
        If (Run > 2) Then Run = 2
        FormatOutNumber ((Seconds \ 60) Mod 60), Run
        Previous = Folded
      Case 115   's
        If (Run > 2) Then Run = 2
        FormatOutNumber (Seconds Mod 60), Run
        Previous = Folded
      Case 116   't
        If (Run >= 5) Then
          Run = 5
          FormatOut FormatWindowsDate(LongTimePattern, Days, Seconds, CalendarYear, CalendarMonth, CalendarDay)
          Previous = Folded
        Else
          Run = 1
          FormatOutPart Section, Position, 1
        End If
      Case 97   'a
        Run = FormatAmPmLength(Section, Position)
        If (Run = 0) Then
          Run = 1
          FormatOutPart Section, Position, 1
        Else
          FormatOut FormatAmPmText(Mid$(Section, Position, Run), HourValue)
          Previous = Folded
        End If
      Case Else
        Run = 1
        FormatOutPart Section, Position, 1
    End Select
    Position = (Position + Run)
  Loop
  FormatDateSection = FormatOutString()
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Makes room in OutBuffer for Count more characters (without memory there is less: FormatOutString raises 7).
Private Sub FormatOutRoom(ByVal Count As Long)
  'Resume Next: a ReDim that fails (no memory) leaves less room; FormatOutString raises 7 for it.
  On Error Resume Next
  If ((OutLength + Count) > OutCapacity) Then
    ReDim Preserve OutBuffer(0 To ((OutLength + Count) + 64))
    FormatOutMeasure
  End If
End Sub

'Sets OutCapacity to the last place OutBuffer really has after a ReDim (-1 for none: a ReDim that failed for
'want of memory leaves it smaller than asked, and the next one tries again).
Private Sub FormatOutMeasure()
  'Resume Next: UBound's error 9 (no array) leaves -1.
  On Error Resume Next
  OutCapacity = -1
  OutCapacity = UBound(OutBuffer)
End Sub

'Writes Count characters of Text from Start into OutBuffer.
Private Sub FormatOutPart(Text As String, ByVal Start As Long, ByVal Count As Long)
  'Resume Next: a character past the room (no memory) is counted, not stored; FormatOutString raises 7.
  On Error Resume Next
  Dim Index As Long
  Dim Code As Long

  If ((Start + Count) > (Len(Text) + 1)) Then Count = ((Len(Text) + 1) - Start)
  If (Count <= 0) Then Exit Sub
  FormatOutRoom Count
  For Index = Start To ((Start + Count) - 1)
    Code = AscW(Mid$(Text, Index, 1))
    If (Code > 32767) Then Code = (Code - 65536)
    OutBuffer(OutLength) = Code
    OutLength = (OutLength + 1)
  Next Index
End Sub

'Returns what was written into OutBuffer as a String ("" for nothing). Without memory (OutBuffer could not grow
'to hold it all, or the String could not be made): error 7, and nothing is read past OutBuffer's end.
Private Function FormatOutString() As String
  If (OutLength > 0) Then
    If (OutLength > (OutCapacity + 1)) Then Err.Raise 7
    FormatOutString = String$(OutLength, 0)
    If (Len(FormatOutString) <> OutLength) Then Err.Raise 7
    Call PlatformCopy(StrPtr(FormatOutString), VarPtr(OutBuffer(0)), (OutLength * 2))
  End If
End Function

'Writes a whole number (0 or more) into OutBuffer with zeros in front up to Count digits (FormatPadded).
Private Sub FormatOutNumber(ByVal Number As Long, ByVal Count As Long)
  'Resume Next: a character past the room (no memory) is counted, not stored; FormatOutString raises 7.
  On Error Resume Next
  Dim Units(0 To 15) As Long
  Dim Used As Long

  Do
    Units(Used) = (48 + (Number Mod 10))
    Number = (Number \ 10)
    Used = (Used + 1)
  Loop While (Number > 0)
  Do While (Used < Count)
    Units(Used) = 48
    Used = (Used + 1)
  Loop
  FormatOutRoom Used
  Do While (Used > 0)
    Used = (Used - 1)
    OutBuffer(OutLength) = Units(Used)
    OutLength = (OutLength + 1)
  Loop
End Sub

'Returns how many times a character (Folded: its code, a letter A to Z in lower case) stands in a row at
'Position, a letter in either case.
Private Function FormatRunLength(Section As String, ByVal Position As Long, ByVal Folded As Long) As Long
  Dim Length As Long
  Dim Code As Long

  Length = Len(Section)
  FormatRunLength = 1
  Do While ((Position + FormatRunLength) <= Length)
    Code = AscW(Mid$(Section, (Position + FormatRunLength), 1))
    If ((Code >= 65) And (Code <= 90)) Then Code = (Code + 32)
    If (Code <> Folded) Then Exit Do
    FormatRunLength = (FormatRunLength + 1)
  Loop
End Function

'Tells whether a date format's section has an AM/PM part (outside quotes and not after \ or *), which makes its
'hours count to 12, also when it comes after them.
Private Function FormatHasAmPm(Section As String) As Boolean
  Dim Position As Long
  Dim Length As Long
  Dim Code As Long

  Length = Len(Section)
  Position = 1
  Do While (Position <= Length)
    Code = AscW(Mid$(Section, Position, 1))
    If (Code = 34) Then
      Position = InStr((Position + 1), Section, """")
      If (Position = 0) Then Exit Function
    ElseIf ((Code = 92) Or (Code = 42)) Then
      Position = (Position + 1)
    ElseIf ((Code = 65) Or (Code = 97)) Then
      If (FormatAmPmLength(Section, Position) > 0) Then
        FormatHasAmPm = True
        Exit Function
      End If
    End If
    Position = (Position + 1)
  Loop
End Function

'Returns what an AM/PM part writes for an hour (0 to 23): AM/PM "AM" or "PM", A/P "A" or "P", in lower case when
'the part is written all in lower case (VB6: "Am/pM" writes "AM"); AMPM the PC's designators.
Private Function FormatAmPmText(ByVal Part As String, ByVal HourValue As Long) As String
  On Error GoTo Failed
  Select Case Len(Part)
    Case 4
      If (HourValue < 12) Then FormatAmPmText = MorningMark Else FormatAmPmText = EveningMark
      Exit Function
    Case 5
      If (HourValue < 12) Then FormatAmPmText = "AM" Else FormatAmPmText = "PM"
    Case Else
      If (HourValue < 12) Then FormatAmPmText = "A" Else FormatAmPmText = "P"
  End Select
  If (Part = LCase$(Part)) Then FormatAmPmText = LCase$(FormatAmPmText)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function
