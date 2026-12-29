Attribute VB_Name = "FormatFns"
Option Explicit
' Format and its kin. VB6 and UBE compile this same file, and their outputs are compared (vb6-lang/measure/m116-format-family
' holds VB6's, made with the Danish settings of the PC). Most formats are put together at random, from the same numbers in
' both. Characters beyond ASCII are written as [hex].
Private mSeed As Long
Private mLine As Long

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function Pick(ByVal N As Long) As Long
    mSeed = (mSeed * 171 + 11213) Mod 53125
    Pick = (mSeed \ 7) Mod N
End Function

Private Function Plain(ByVal Text As String) As String
    Dim i As Long, u As Long, r As String
    For i = 1 To Len(Text)
        u = AscW(Mid$(Text, i, 1)) And &HFFFF&
        If u < 32 Or u > 126 Then r = r & "[" & Hex$(u) & "]" Else r = r & ChrW$(u)
    Next
    Plain = r
End Function

Private Function TheValue(ByVal N As Long) As Variant
    Select Case N
    Case 0: TheValue = 0
    Case 1: TheValue = 5
    Case 2: TheValue = -5
    Case 3: TheValue = 1234567.891
    Case 4: TheValue = -1234.5
    Case 5: TheValue = 0.005
    Case 6: TheValue = 0.0449
    Case 7: TheValue = 99999.995
    Case 8: TheValue = -0.5
    Case 9: TheValue = 1.5E+20
    Case 10: TheValue = 1.234567E-10
    Case 11: TheValue = CCur("1000000")
    Case 12: TheValue = CCur("-77") / 100
    Case 13: TheValue = CSng(0.1)
    Case 14: TheValue = CDec("12345678901234567890")
    Case 15: TheValue = True
    Case 16: TheValue = CByte(200)
    Case 17: TheValue = "1234"
    Case 18: TheValue = "abc"
    Case 19: TheValue = ""
    Case 20: TheValue = Null
    Case 21: TheValue = #1/5/2026 1:02:03 PM#
    Case 22: TheValue = "50%"
    Case 23: TheValue = 123456789012345#
    Case 24: TheValue = 1E+15
    Case 25: TheValue = "2026-01-05"
    Case 26: TheValue = "13:02:03"
    Case 27: TheValue = "True"
    Case 28: TheValue = Empty
    Case 29: TheValue = CVErr(5)
    Case 30: TheValue = "-1234567"
    Case 31: TheValue = "12345678901234567890"
    Case 32: TheValue = "1e20"
    Case 33: TheValue = "(5)"
    Case 34: TheValue = " 7 "
    Case 35: TheValue = "&H10"
    Case 36: TheValue = CSng(16777216)
    Case 37: TheValue = CSng(1E+20)
    Case 38: TheValue = 1 / 3
    Case 39: TheValue = CDec(1) / 3
    End Select
End Function

Private Function TheDate(ByVal N As Long) As Variant
    Select Case N
    Case 0: TheDate = #1/5/2026 1:02:03 PM#
    Case 1: TheDate = #12/31/1999#
    Case 2: TheDate = #6:07:08 AM#
    Case 3: TheDate = CDate(0)
    Case 4: TheDate = #2/29/2000 12:00:00 PM#
    Case 5: TheDate = #10/11/2025 12:30:00 AM#
    Case 6: TheDate = #1/1/100#
    Case 7: TheDate = #12/31/9999 11:59:59 PM#
    Case 8: TheDate = 36526.75
    Case 9: TheDate = CDate(-1.25)
    Case 10: TheDate = #7/4/1950 11:59:59 PM#
    Case 11: TheDate = 36525 + 86399.7 / 86400
    Case 12: TheDate = "abc"
    Case 13: TheDate = Null
    Case 14: TheDate = "36526"
    Case 15: TheDate = True
    Case 16: TheDate = 1E+20
    Case 17: TheDate = CCur(2)
    Case 18: TheDate = Empty
    Case 19: TheDate = "2026-01-05"
    Case 20: TheDate = "50%"
    Case 21: TheDate = CVErr(5)
    End Select
End Function

Private Function NumberPart(ByVal N As Long) As String
    Select Case N
    Case 0 To 4: NumberPart = "0"
    Case 5 To 8: NumberPart = "#"
    Case 9: NumberPart = "00"
    Case 10: NumberPart = "##"
    Case 11 To 14: NumberPart = "."
    Case 15 To 18: NumberPart = ","
    Case 19: NumberPart = "%"
    Case 20: NumberPart = "E+0"
    Case 21: NumberPart = "e-00"
    Case 22: NumberPart = "E+###"
    Case 23: NumberPart = "E-#0"
    Case 24: NumberPart = "$"
    Case 25: NumberPart = " "
    Case 26: NumberPart = "x"
    Case 27: NumberPart = "\0"
    Case 28: NumberPart = """q0"""
    Case 29 To 31: NumberPart = ";"
    Case 32: NumberPart = "*0"
    Case 33: NumberPart = "[0]"
    Case 34: NumberPart = "-"
    Case 35: NumberPart = "("
    Case 36: NumberPart = ")"
    Case 37: NumberPart = "E"
    Case 38: NumberPart = "d"
    Case 39: NumberPart = "@"
    End Select
End Function

Private Function DatePiece(ByVal N As Long) As String
    Select Case N
    Case 0: DatePiece = "d"
    Case 1: DatePiece = "dd"
    Case 2: DatePiece = "ddd"
    Case 3: DatePiece = "dddd"
    Case 4: DatePiece = "ddddd"
    Case 5: DatePiece = "dddddd"
    Case 6: DatePiece = "m"
    Case 7: DatePiece = "mm"
    Case 8: DatePiece = "mmm"
    Case 9: DatePiece = "mmmm"
    Case 10: DatePiece = "y"
    Case 11: DatePiece = "yy"
    Case 12: DatePiece = "yyy"
    Case 13: DatePiece = "yyyy"
    Case 14: DatePiece = "h"
    Case 15: DatePiece = "hh"
    Case 16: DatePiece = "Hh"
    Case 17: DatePiece = "n"
    Case 18: DatePiece = "nn"
    Case 19: DatePiece = "s"
    Case 20: DatePiece = "ss"
    Case 21: DatePiece = "q"
    Case 22: DatePiece = "w"
    Case 23: DatePiece = "c"
    Case 24 To 27: DatePiece = ":"
    Case 28 To 30: DatePiece = "/"
    Case 31 To 35: DatePiece = " "
    Case 36: DatePiece = "AM/PM"
    Case 37: DatePiece = "am/pm"
    Case 38: DatePiece = "A/P"
    Case 39: DatePiece = "a/p"
    Case 40: DatePiece = "ttttt"
    Case 41: DatePiece = "t"
    Case 42: DatePiece = "a"
    Case 43: DatePiece = "g"
    Case 44: DatePiece = "e"
    Case 45: DatePiece = "o"
    Case 46: DatePiece = "\d"
    Case 47: DatePiece = """at"""
    Case 48: DatePiece = "."
    Case 49: DatePiece = "0"
    Case 50: DatePiece = "-"
    Case 51: DatePiece = "ww"
    Case 52: DatePiece = ";"
    Case 53: DatePiece = "mmmmm"
    Case 54: DatePiece = "ddddddd"
    Case 55: DatePiece = "AMPM"
    Case 56: DatePiece = "[h]"
    Case 57: DatePiece = ","
    End Select
End Function

Private Function TextPart(ByVal N As Long) As String
    Select Case N
    Case 0 To 4: TextPart = "@"
    Case 5: TextPart = "@@@"
    Case 6 To 9: TextPart = "&"
    Case 10: TextPart = "&&&"
    Case 11: TextPart = "!"
    Case 12: TextPart = "<"
    Case 13: TextPart = ">"
    Case 14: TextPart = "-"
    Case 15: TextPart = " "
    Case 16: TextPart = "\@"
    Case 17: TextPart = """lit"""
    Case 18: TextPart = "x"
    Case 19: TextPart = ";"
    Case 20: TextPart = "0"
    Case 21: TextPart = "d"
    Case 22: TextPart = "*@"
    End Select
End Function

Private Sub One(ByVal Head As String, V As Variant, ByVal F As String)
    Dim s As String
    On Error Resume Next
    s = Format$(V, F)
    If Err.Number <> 0 Then s = "error " & Err.Number Else s = Plain(s) & "|"
    mLine = mLine + 1
    W mLine & " " & Head & " {" & F & "} = " & s
End Sub

Private Sub RandomFormats(ByVal Kind As Long, ByVal Count As Long)
    Dim i As Long, k As Long, n As Long, f As String
    For i = 1 To Count
        f = ""
        For k = 1 To 1 + Pick(8)
            Select Case Kind
            Case 1: f = f & NumberPart(Pick(37))
            Case 2: f = f & NumberPart(Pick(40))
            Case 3: f = f & DatePiece(Pick(52))
            Case 4: f = f & DatePiece(Pick(58))
            Case 5: f = f & TextPart(Pick(20))
            Case 6: f = f & TextPart(Pick(23))
            End Select
        Next
        If Kind = 3 Or Kind = 4 Then
            n = Pick(22)
            One "date" & n, TheDate(n), f
        Else
            n = Pick(40)
            One "val" & n, TheValue(n), f
        End If
    Next
End Sub

Private Sub NamedFormats()
    Dim i As Long, k As Long, f As String
    For k = 1 To 17
        f = Choose(k, "General Number", "currency", "FIXED", "Standard", "Percent", "Scientific", "General Date", "Long Date", "Short Date", _
            "Long Time", "Medium Time", "Short Time", "Medium Date", "", " Fixed", "[Red]", "[Red]0")
        For i = 0 To 39
            One "val" & i, TheValue(i), f
        Next
        For i = 0 To 21
            One "date" & i, TheDate(i), f
        Next
    Next
End Sub

Private Function Usual(ByVal N As Long) As String
    Select Case N
    Case 0: Usual = "##0.0E+0"
    Case 1: Usual = "#0.0E+0"
    Case 2: Usual = "0.###E+0"
    Case 3: Usual = "#.##E-00"
    Case 4: Usual = "0.00E+000"
    Case 5: Usual = "##0.##e+0"
    Case 6: Usual = "0.0###"
    Case 7: Usual = "#,###"
    Case 8: Usual = "#,##0.###"
    Case 9: Usual = "0.0%"
    Case 10: Usual = "(0.00)"
    Case 11: Usual = "#,##0.00;(#,##0.00)"
    Case 12: Usual = "#,##0;-#,##0;zero;null"
    Case 13: Usual = "00000"
    Case 14: Usual = "000-00-0000"
    Case 15: Usual = "(###) ###-####"
    Case 16: Usual = "\$#,##0"
    Case 17: Usual = "$ #,##0.00 ;($ #,##0.00)"
    Case 18: Usual = ".00"
    Case 19: Usual = "#.00"
    Case 20: Usual = "0."
    Case 21: Usual = "#"
    Case 22: Usual = "##.##%"
    Case 23: Usual = "#,##0.0,"
    Case 24: Usual = "#,##0,,""M"""
    Case 25: Usual = "0.00;;""-"""
    Case 26: Usual = "0;0;"
    Case 27: Usual = "#.##########"
    Case 28: Usual = "0.000000000000000000"
    Case 29: Usual = "000,000,000"
    Case 30: Usual = """Total: ""#,##0.00"
    Case 31: Usual = "#,##0.00 kr"
    Case 32: Usual = "yyyy-mm-dd hh:nn:ss"
    Case 33: Usual = "m/d/yy h:mm AM/PM"
    Case 34: Usual = "dddd, mmmm d, yyyy"
    Case 35: Usual = "h:mm:ss a/p"
    Case 36: Usual = "mmm-yy"
    Case 37: Usual = "\Qq yyyy"
    Case 38: Usual = "hh:mm"
    Case 39: Usual = "mm:ss"
    Case 40: Usual = "yyyymmdd"
    Case 41: Usual = "d/m"
    Case 42: Usual = "ddd dd mmm"
    Case 43: Usual = "c"
    Case 44: Usual = "ddddd ttttt"
    Case 45: Usual = "dddddd"
    Case 46: Usual = ">"
    Case 47: Usual = "<"
    Case 48: Usual = "@@@@@@@@@@"
    Case 49: Usual = "!@@@@@"
    Case 50: Usual = "(@@@) @@@-@@@@"
    Case 51: Usual = "&&&&&"
    Case 52: Usual = "!&&&"
    Case 53: Usual = "@;empty"
    Case 54: Usual = ">@@@@@;""-"""
    End Select
End Function

Private Sub UsualFormats()
    Dim i As Long, k As Long
    For k = 0 To 54
        For i = 0 To 39
            One "val" & i, TheValue(i), Usual(k)
        Next
        For i = 0 To 21
            One "date" & i, TheDate(i), Usual(k)
        Next
    Next
End Sub

Private Sub Layouts()
    Dim i As Long, k As Long, a As Long, b As Long, c As Long, d As Long, s As String, v As Variant
    On Error Resume Next
    For i = 0 To 39
        For k = 1 To 12
            a = Pick(6) - 1
            b = Pick(3) - 2
            c = Pick(3) - 2
            d = Pick(3) - 2
            v = TheValue(i)
            Err.Clear
            Select Case k Mod 3
            Case 0: s = FormatNumber(v, a, b, c, d)
            Case 1: s = FormatCurrency(v, a, b, c, d)
            Case 2: s = FormatPercent(v, a, b, c, d)
            End Select
            If Err.Number <> 0 Then s = "error " & Err.Number Else s = Plain(s) & "|"
            W "layout" & (k Mod 3) & " val" & i & " (" & a & "," & b & "," & c & "," & d & ") = " & s
        Next
    Next
    For i = 0 To 21
        For k = -1 To 5
            v = TheDate(i)
            Err.Clear
            s = FormatDateTime(v, k)
            If Err.Number <> 0 Then s = "error " & Err.Number Else s = Plain(s) & "|"
            W "moment date" & i & " " & k & " = " & s
        Next
    Next
End Sub

Private Sub Names()
    Dim i As Long, k As Long, s As String
    On Error Resume Next
    For i = 0 To 13
        Err.Clear
        s = MonthName(i)
        s = s & " " & MonthName(i, True)
        If Err.Number <> 0 Then s = "error " & Err.Number Else s = Plain(s) & "|"
        W "month " & i & " = " & s
    Next
    For i = 0 To 8
        For k = -1 To 8
            Err.Clear
            s = WeekdayName(i, False, k)
            s = s & " " & WeekdayName(i, True, k)
            If Err.Number <> 0 Then s = "error " & Err.Number Else s = Plain(s) & "|"
            W "weekday " & i & " " & k & " = " & s
        Next
    Next
End Sub

Private Sub Arguments()
    Dim s As String, i As Long
    On Error Resume Next
    For i = 1 To 13
        Err.Clear
        s = ""
        Select Case i
        Case 1: s = Format(1, "0", 8)
        Case 2: s = Format(1, "0", 1, 4)
        Case 3: s = Format(1, "0", -1)
        Case 4: s = Format(#1/4/2026#, "w ww", 2, 2)
        Case 5: s = Format(#1/4/2026#, "w ww", 0, 0)
        Case 6: s = Format(5, 0)
        Case 7: s = Format(5, Null)
        Case 8: s = Format(5, , 3)
        Case 9: s = TypeName(Format(5, "0")) & TypeName(Format(Null, "0")) & TypeName(Format$(5))
        Case 10: s = Format(Nothing, "0")
        Case 11: s = Format(FirstWeekOfYear:=3, Format:="ww", Expression:=#1/4/2026#)
        Case 12: s = FormatNumber(1, 2, 1)
        Case 13: s = FormatNumber(1.5, -2)
        End Select
        If Err.Number <> 0 Then s = "error " & Err.Number Else s = Plain(s) & "|"
        W "argument " & i & " = " & s
    Next
End Sub

Public Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    mSeed = 17
    Arguments
    NamedFormats
    UsualFormats
    Layouts
    Names
    RandomFormats 1, 5000
    RandomFormats 2, 1000
    RandomFormats 3, 4000
    RandomFormats 4, 1500
    RandomFormats 5, 1500
    RandomFormats 6, 500
    Calendar = vbCalHijri
    W "Hijri"
    Names
    RandomFormats 3, 500
#If UBE Then
#Else
    Close #1
#End If
End Sub
