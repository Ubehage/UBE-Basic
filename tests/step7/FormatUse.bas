Attribute VB_Name = "FormatUse"
' What Format and its kin have beyond VB6, and what must hold in every locale: no limits of length, whole LongLongs and
' Decimals, numbers and dates in texts by UBE's own rules, threads. (In Thai six fail by design: years are Buddhist, as in VB6.) Run with "mem" it goes on for 6 seconds, to watch the memory.
Option Explicit
Private mPassed As Long
Private mFailed As Long
Private P As String         ' the point, the thousands separator and the minus of the user
Private G As String
Private N As String
Private Const EnglishMonths As String = "January February March April May June July August September October November December"
Private Const EnglishDays As String = "Sunday Monday Tuesday Wednesday Thursday Friday Saturday"

Private Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        mPassed = mPassed + 1
    Else
        mFailed = mFailed + 1
        Console.WriteLine "FAILED " & Name & ": [" & Got & "] should be [" & Want & "]"
    End If
End Sub

Private Function Fails(V As Variant, ByVal Kind As Long, ByVal Arg As Long) As Long
    Dim s As String
    On Error Resume Next
    Select Case Kind
    Case 1: s = Format(V, "0", Arg)
    Case 2: s = FormatNumber(V, Arg)
    Case 3: s = FormatDateTime(V, Arg)
    Case 4: s = MonthName(Arg)
    Case 5: s = WeekdayName(Arg)
    Case 6: s = Format(V, "yyyy")
    Case 7: s = FormatCurrency(V, 0, Arg)
    End Select
    Fails = Err.Number
End Function

Private Sub Lengths()
    Dim s As String, i As Long
    s = String$(5000, "a")
    Chk "long text", Format$(s), s
    Chk "long text @", Format$(s, "@"), s
    Chk "long text >", Format$(s, ">"), UCase$(s)
    Chk "long format 0", Format$(1, String$(4000, "0")), String$(3999, "0") & "1"
    Chk "long format @", Format$("b", String$(4000, "@")), Space$(3999) & "b"
    Chk "long literal", Format$(1, "0" & String$(3000, "x") & "y"), "1" & String$(3000, "x") & "y"
    Chk "long quoted", Format$(1, "0""" & String$(700, "q") & """"), "1" & String$(700, "q")
    Chk "300 decimals", FormatNumber(1.5, 300), "1" & P & "5" & String$(299, "0")
    Chk "300 decimals %", FormatPercent(0.5, 300), "50" & P & String$(300, "0") & "%"
    Chk "1000 decimals", Len(FormatNumber(1, 1000)) & "", "1002"
    For i = 1 To 300
        If Len(Format$(i, String$(i, "0"))) <> i Then If Len(CStr(i)) <= i Then Chk "length " & i, "wrong", ""
    Next
    Chk "literals at 256", Mid$(Format$(1, String$(261, "#") & "0""AB"""), 1), "1AB"
End Sub

Private Sub Numbers()
    Dim v As Variant, i As Long, x As LongLong, s As String
    Chk "LongLong", Format$(9223372036854775807^, "0"), "9223372036854775807"
    Chk "LongLong min", Format$(-9223372036854775807^ - 1, "0"), N & "9223372036854775808"
    Chk "LongLong groups", Format$(1234567890123456789^, "#,##0"), "1" & G & "234" & G & "567" & G & "890" & G & "123" & G & "456" & G & "789"
    Chk "Decimal", Format$(CDec("79228162514264337593543950335"), "0"), "79228162514264337593543950335"
    Chk "Decimal small", Format$(CDec("0.0000000000000000000000000001"), "0." & String$(28, "0")), "0" & P & String$(27, "0") & "1"
    Chk "text number", Format$("12.50", "0.000"), "12" & P & "500"
    Chk "text number plain", Format$("12.50"), "12" & P & "5"
    Chk "text groups", Format$("1,234.5", "0.0"), "1234" & P & "5"
    Chk "text of 40 digits", Format$("1234567890123456789012345678901234567890", "0"), "1234567890123456789012345678901234567890"
    Chk "text of 30 decimals", Format$("0.123456789012345678901234567891", "0." & String$(30, "0")), "0" & P & "123456789012345678901234567891"
    Chk "text %", Format$("12.5%", "0.0000"), "0" & P & "1250"
    Chk "text True", Format$("True", "0"), N & "1"
    Chk "text words", Format$("True", "Yes/No") & Format$("False", "On/Off") & Format$(0, "True/False"), "YesOffFalse"
    Chk "words", Format$(5, "yes/NO") & Format$(-1, "On/Off") & Format$(Null, "Yes/No") & Format$("x", "Yes/No"), "YesOnx"
    Chk "half", Format$(0.5, "0") & Format$(1.5, "0") & Format$(2.5, "0") & Format$(CDec("2.5"), "0") & Format$(2.5@, "0"), "12333"
    Chk "2.675", Format$(2.675, "0.00"), "2" & P & "68"
    Chk "1.005", Format$(1.005, "0.00"), "1" & P & "01"
    Chk "carry", Format$(999.995, "0.00") & Format$(9.99, "0") & Format$(0.96, "#.#"), "1000" & P & "00101" & P
    Chk "minus zero", Format$(-0.001, "0.00") & Format$(-0.001, "0.0;(0.0);z") & Format$(-0.4, "0;-0"), "0" & P & "00z0"
    Chk "sections", Format$(5, "p0;n0;z;u") & Format$(-5, "p0;n0;z;u") & Format$(0, "p0;n0;z;u") & Format$(Null, "p0;n0;z;u"), "p5n5zu"
    Chk "phone", Format$(2125551234^, "(###) ###-####"), "(212) 555-1234"
    Chk "exponent", Format$(12345, "0.00E+00") & Format$(0.00012, "0.0e-0") & Format$(0, "0.0E+0"), "1" & P & "23E+041" & P & "2e-40" & P & "0E+0"
    Chk "engineering", Format$(123456, "##0.0E+0"), "123" & P & "5E+3"
    Chk "scaling", Format$(1234567, "0,,") & Format$(1234567, "#,##0,") & Format$(1500, "0,.0"), "11" & G & "2351" & P & "5"
    Chk "large", Format$(1.5E+300, "0"), "15" & String$(299, "0")
    Chk "small", Format$(1.5E-10, "0.000000000000"), "0" & P & "000000000150"
    v = 1E+300 * 10
    ' every whole number of 1 to 19 digits comes back as it was
    x = 7
    For i = 1 To 18
        s = s & Format$(x, "0") & Format$(-x, "0")
        If Format$(x, "0") <> CStr(x) Then Chk "whole " & x, Format$(x, "0"), CStr(x)
        x = x * 10 + i Mod 10
    Next
    Chk "whole numbers", Len(s) & "", "360"
    Chk "FormatNumber", FormatNumber(1234.567, 1, , , vbFalse) & FormatNumber(0.5, 1, vbFalse) & FormatNumber(-2, 0, , vbTrue), "1234" & P & "6" & P & "5(2)"
    Chk "FormatPercent", FormatPercent(0.256, 1), "25" & P & "6%"
    Chk "FormatNumber empty", FormatNumber(Empty) & FormatNumber(Null) & FormatPercent(Null) & FormatCurrency(Empty), ""
End Sub

' Name, but the English one where the days of the week are written in Chinese characters or in Korean: Format has it so there.
Private Function NameOr(ByVal Name As String, ByVal English As String, ByVal Index As Long, ByVal Brief As Boolean) As String
    NameOr = Name
    If (AscW(WeekdayName(1, False, vbSunday)) And &HFFFF&) < &H2E80& Then Exit Function
    NameOr = Split(English, " ")(Index - 1)
    If Brief Then NameOr = Left$(NameOr, 3)
End Function

Private Sub Dates()
    Dim d As Date, i As Long, s As String
    d = #1/5/2026 1:02:03 PM#
    Chk "iso", Format$(d, "yyyy\-mm\-dd hh\:nn\:ss"), "2026-01-05 13:02:03"
    Chk "minutes", Format$(d, "hhmmss mm"), "130203 01"
    Chk "noon", Format$(d, "h AM/PM h am/pm hh A/P h a/p"), "1 PM 1 pm 01 P 1 p"
    Chk "midnight", Format$(#12:30:00 AM#, "h AM/PM") & Format$(#12:30:00 PM#, "h AM/PM"), "12 AM12 PM"
    Chk "parts", Format$(d, "q y yy w ww", vbSunday, vbFirstJan1), "1 5 26 2 2"
    Chk "week", Format$(#12/29/2025#, "ww", vbMonday, vbFirstFourDays) & Format$(#12/31/2024#, "ww", vbMonday, vbFirstFourDays), "11"
    Chk "text date", Format$("2026-01-05", "d\.m\.yyyy") & Format$("13:02", "h\.n"), "5.1.202613.2"
    Chk "number date", Format$(36526, "yyyymmdd") & Format$("36526", "yyyymmdd"), "2000010120000101"
    Chk "early", Format$(DateSerial(5, 2, 3), "yyyymmdd"), "00050203"
    Chk "last second", Format$(#12/31/9999 11:59:59 PM#, "yyyymmddhhnnss"), "99991231235959"
    Chk "Short Time", Replace(Format$(d, "Short Time"), Mid$(Format$(d, ":"), 1), ":"), "13:02"
    Chk "FormatDateTime", FormatDateTime(d, vbShortTime), Format$(d, "Short Time")
    Chk "same", FormatDateTime(d, vbLongDate) & FormatDateTime(d, vbShortDate) & FormatDateTime(d, vbLongTime) & FormatDateTime(d), _
        Format$(d, "Long Date") & Format$(d, "Short Date") & Format$(d, "Long Time") & Format$(d, "General Date")
    Chk "not a date", Format$("abc", "yyyy"), "abc"
    Chk "null date", Format$(Null, "yyyy;x;y;z"), ""
    For i = 1 To 12
        s = s & Format$(DateSerial(2026, i, 1), "mm")
        Chk "month " & i, NameOr(MonthName(i), EnglishMonths, i, False), Format$(DateSerial(2026, i, 1), "mmmm")
        Chk "short month " & i, NameOr(MonthName(i, True), EnglishMonths, i, True), Format$(DateSerial(2026, i, 1), "mmm")
    Next
    Chk "months", s, "010203040506070809101112"
    For i = 1 To 7
        Chk "day " & i, NameOr(WeekdayName(i, False, vbSunday), EnglishDays, i, False), Format$(i, "dddd")
        Chk "short day " & i, NameOr(WeekdayName(i, True, vbMonday), EnglishDays, i Mod 7 + 1, True), Format$(i + 1, "ddd")
    Next
    Calendar = vbCalHijri
    Chk "Hijri", Format$(#1/1/2000#, "dd/mm/yyyy"), Format$(#1/1/2000#, "dd") & Format$(d, "/") & "09" & Format$(d, "/") & "1420"
    Chk "Hijri month", Format$(#1/1/2000#, "mmmm"), MonthName(9)
    Chk "Hijri name", AscW(MonthName(1)) & " " & Len(MonthName(12)), "1605 8"
    Calendar = vbCalGreg
End Sub

Private Sub Errors()
    Chk "first day", Fails(1, 1, 8) & " " & Fails(1, 1, -1) & " " & Fails(1, 1, 0), "5 5 0"
    Chk "decimals", Fails(1, 2, -2) & " " & Fails("abc", 2, 1) & " " & Fails(Nothing, 2, 1), "5 13 91"
    Chk "moment", Fails(1, 3, 5) & " " & Fails("abc", 3, 0) & " " & Fails(Null, 3, 0), "5 13 0"
    Chk "names", Fails(1, 4, 0) & " " & Fails(1, 4, 13) & " " & Fails(1, 5, 0) & " " & Fails(1, 5, 8), "5 5 5 5"
    Chk "too large a date", Fails(1E+20, 6, 0) & " " & Fails("1e20", 6, 0), "6 6"
    Chk "tristate", Fails(1, 7, 1) & "", "5"
    On Error Resume Next
    Err.Raise 7
    Chk "Err stays", Format$("abc", "0") & Format$("abc") & Err.Number, "abcabc7"
End Sub

' What every thread must get: made of texts, numbers and dates.
Private Function Mixed(ByVal Seed As Long) As String
    Dim i As Long, s As String
    For i = 1 To 40
        s = s & Format$(Seed * i / 7, "#,##0.000") & Format$(DateSerial(2000, Seed, i), "dddd d mmmm yyyy") & _
            FormatCurrency(Seed - i) & Format$("t" & i, ">@@@@")
    Next
    Mixed = s
End Function

Private Function Many(ByVal Seed As Long, ByVal Want As String) As Long
    Dim i As Long
    For i = 1 To 200
        If Mixed(Seed) <> Want Then Many = Many + 1
    Next
End Function

Private Sub Threads()
    Dim t(1 To 8) As Thread, want(1 To 8) As String, i As Long, bad As Long
    For i = 1 To 8
        want(i) = Mixed(i)
    Next
    For i = 1 To 8
        Set t(i) = CallNew Many(i, want(i))
    Next
    For i = 1 To 8
        t(i).Wait
        bad = bad + t(i).Result
    Next
    Chk "threads", bad & "", "0"
End Sub

Sub Main(): Console.Show
    Dim t As Double
    P = Mid$(Format$(0.5, "0.0"), 2, 1)
    G = Mid$(Format$(1000, "0,000"), 2, 1)
    N = Left$(Format$(-1, "0"), 1)
    If Trim$(Command) = "mem" Then
        t = Timer
        Do While Abs(Timer - t) < 6
            Lengths
            Numbers
            Dates
            Errors
        Loop
    End If
    Lengths
    Numbers
    Dates
    Errors
    Threads
    Console.WriteLine mPassed & " passed, " & mFailed & " failed"
End Sub
