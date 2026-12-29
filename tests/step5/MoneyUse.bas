Attribute VB_Name = "MoneyUse"
Option Explicit
' Currency where UBE goes beyond VB6 or differs from it (compiler/DESIGN.md "Currency"): prints only
' what is wrong, then how many checks were made.

#Const MA = 1.5@
#Const MB = MA * 3@ + 1
#Const BIG = 922337203685477.5807@

Private Const SMALLEST As Currency = -922337203685477.5808@
Private Const LARGEST = 922337203685477.5807@
Private Const KTEXT As Currency = "1.23455"
Private Const KLONG As Currency = 922337203685477
Private Const KBIGCMP = 9223372036854775807 > 1@
Private Const KRATIO = 0.3@ / 0.1@

Private Enum Steps
    One = 1.4@
    Two = 1.5@
End Enum

Private Type Price
    Name As String * 3
    Net As Currency
    Tax As Currency
End Type

#If Linux Then
Private Declare Function Same Lib "libc.so.6" Alias "llabs" (ByVal Value As Currency) As Currency
Private Declare Function SameAny Lib "libc.so.6" Alias "llabs" (ByVal Value As Any) As Currency
Private Declare Function CopyAll Lib "libc.so.6" Alias "memcpy" (ByRef Target As Currency, ByRef Source As Any, ByVal Size As LongPtr) As LongPtr
#Else
' (EncodePointer gives a changed value, DecodePointer the first one again)
Private Declare Function Encoded Lib "kernel32" Alias "EncodePointer" (ByVal Value As Currency) As Currency
Private Declare Function EncodedAny Lib "kernel32" Alias "EncodePointer" (ByVal Value As Any) As Currency
Private Declare Function Decoded Lib "kernel32" Alias "DecodePointer" (ByVal Value As Currency) As Currency
Private Declare Function CopyAll Lib "kernel32" Alias "RtlMoveMemory" (ByRef Target As Currency, ByRef Source As Any, ByVal Size As LongPtr) As LongPtr
#End If
Private Checks As Long, Failed As Long
Private Totals(1 To 4) As Currency

Private Sub Ck(ByVal What As String, ByVal Got As String, ByVal Want As String)
    Checks = Checks + 1
    If Got <> Want Then Failed = Failed + 1: Console.WriteLine What & ": " & Got & " instead of " & Want
End Sub

Private Function E() As String
    If Err.Number <> 0 Then E = " e" & Err.Number
    Err.Clear
End Function

Private Function All(ByVal L As LongLong, ByVal C As Currency) As String
    All = (L = C) & (L <> C) & (L < C) & (L > C) & (L <= C) & (L >= C) & " " & (C = L) & (C <> L) & (C < L) & (C > L) & (C <= L) & (C >= L)
End Function

Private Sub Compares()
    Const EQ As String = "TrueFalseFalseFalseTrueTrue TrueFalseFalseFalseTrueTrue"
    Const MORE As String = "FalseTrueFalseTrueFalseTrue FalseTrueTrueFalseTrueFalse"
    Const LESS As String = "FalseTrueTrueFalseTrueFalse FalseTrueFalseTrueFalseTrue"
    Ck "max 1", All(9223372036854775807, 1@), MORE
    Ck "min 1", All(-9223372036854775807 - 1, 1@), LESS
    Ck "max max", All(9223372036854775807, LARGEST), MORE
    Ck "min min", All(-9223372036854775807 - 1, SMALLEST), LESS
    Ck "above", All(922337203685478, LARGEST), MORE
    Ck "below", All(922337203685477, LARGEST), LESS
    Ck "equal", All(922337203685477, 922337203685477@), EQ
    Ck "neg above", All(-922337203685477, SMALLEST), MORE
    Ck "neg below", All(-922337203685478, SMALLEST), LESS
    Ck "fraction", All(2, 1.9999@), MORE
    Ck "zero", All(0, -0.0001@), MORE
    Ck "const", KBIGCMP, "True"
    Dim b As Boolean, y As Byte, i As Integer, c As Currency
    b = True: y = 5: i = -3
    Ck "Boolean", (b = -1@) & (b < 0@), "TrueTrue"
    Ck "Byte", (y = 5@) & (y > 4.9999@), "TrueTrue"
    Ck "Integer", (i = -3@) & (i < -2.9999@), "TrueTrue"
    c = 1.5
    Ck "Boolean text", ("True" = b), "True"
    Select Case 9223372036854775807
    Case c: Ck "Case", "Case c", "Case Is > c"
    Case Is > c: Ck "Case", "Case Is > c", "Case Is > c"
    End Select
    Select Case c
    Case "1.5": Ck "Case text", "1.5", "1.5"
    Case Else: Ck "Case text", "Else", "1.5"
    End Select
    Select Case "1.5"
    Case 1 To 1.4@: Ck "Case range", "1 To 1.4", "1.5 To 1.6"
    Case 1.5@ To 1.6@: Ck "Case range", "1.5 To 1.6", "1.5 To 1.6"
    End Select
End Sub

Private Sub Values()
    Dim c As Currency, l As LongLong, x As Double, f As Single, p As Price, q As Price
    On Error Resume Next
    Ck "smallest", SMALLEST & " " & -922337203685477.5808@, "-922337203685477.5808 -922337203685477.5808"
    Ck "text const", KTEXT, "1.2346"
    Ck "KLONG", KLONG, "922337203685477"
    Ck "Enum", One & " " & Two, "1 2"
    Ck "ratio", KRATIO & " " & (KRATIO = 3#), "3 True"
    c = 0.3@: x = c / 0.1@: Ck "0.3/0.1", (x = 3#), "True"
    c = 0.1@: x = c * 3#: Ck "0.1*3#", (x = 0.3), "True"
    c = 7: l = 922337203685478: c = l: Ck "from LongLong", c & E(), "7 e6"
    l = -922337203685477: c = l: Ck "from LongLong", c & E(), "-922337203685477"
    c = SMALLEST: l = c: Ck "to LongLong", l, "-922337203685478"
    c = 7: c = -SMALLEST: Ck "-smallest", c & E(), "7 e6"
    c = 5000000000@: Ck "\", (c \ 2) & " " & (c Mod 7), "2500000000 2"
    Ck "And", (c And 4294967295@), "705032704"
    l = 3000000000: c = 0.5: Ck "LongLong*c", l * c & " " & c * l & " " & (l + c) & " " & (c - l), "1500000000 1500000000 3000000000.5 -2999999999.5"
    l = 1844674407370955: c = 0.5: Ck "LongLong beyond*c", c * l, "922337203685477.5"
    c = SMALLEST: Ck "smallest*0.5@", c * 0.5@, "-461168601842738.7904"
    c = 7: c = SMALLEST * SMALLEST: Ck "smallest squared", c & E(), "7 e6"
    c = 30370004.9997@: Ck "square", c * c, "922337203681802.997"
    c = 7: c = 30370005.0002@ * 30370005.0002@: Ck "square too large", c & E(), "7 e6"
    c = 7: c = SMALLEST * 1.0000@: Ck "smallest*1@", c & E(), "-922337203685477.5808"
    ' the ends of the Doubles
    c = 3@: x = 1E+308: x = 7: x = 1E+308 * c: Ck "1E308*3", x & E(), "7 e6"
    x = c * 1E-320: Ck "3*1E-320", (x = 3E-320) & E(), "True"
    x = 0.5@ * 5E-324: Ck "0.5*5E-324", x & E(), "0"
    x = 1.5@ * 5E-324: Ck "1.5*5E-324", (x = 1E-323) & E(), "True"
    x = 1E-320 / c: Ck "1E-320/3", (x = 1E-320 / 3#) & E(), "True"
    x = 7: x = c / 1E-310: Ck "3/1E-310", x & E(), "7 e6"
    x = 7: x = 1E+308 / 0.0001@: Ck "1E308/0.0001", x & E(), "7 e6"
    x = 7: c = 0: x = 5# / c: Ck "5#/0@", x & E(), "7 e11"
    x = 7: x = 5@ / 0#: Ck "5@/0#", x & E(), "7 e11"
    x = 7: x = c / 0#: Ck "0@/0#", x & E(), "7 e6"
    x = 7: x = 5 / c: Ck "5/0@", x & E(), "7 e11"
    x = -2.5: x = c * x: Ck "0@*-2.5", (x = 0), "True"
    ' a Single halfway: 16777217 lies between two Singles, a ten-thousandth decides
    f = 16777217@: Ck "Single half", CDbl(f), "16777216"
    f = 16777217.0001@: Ck "Single above", CDbl(f), "16777218"
    f = 16777218.9999@: Ck "Single below", CDbl(f), "16777218"
    f = -16777217.0001@: Ck "Single -above", CDbl(f), "-16777218"
    f = 562949986975744.0001@: Ck "Single large above", CDbl(f) - 562949953421312#, "67108864"
    f = 562949986975743.9999@: Ck "Single large below", CDbl(f) - 562949953421312#, "0"
    ' Types, arrays, ByRef to a Declare
    p.Name = "abc": p.Net = 12.5: p.Tax = p.Net * 0.25@: q = p
    Ck "Type", q.Name & q.Net & " " & q.Tax & " " & Len(q) & " " & LenB(q), "abc12.5 3.125 19 24"
    Ck "Len", Len(c) & " " & LenB(c), "8 8"
    Dim t As Currency
#If Linux Then
    c = Same(-1.5@): t = SameAny(-2.25@)
#Else
    c = Decoded(Encoded(1.5@)): t = Decoded(EncodedAny(2.25@))
#End If
    Ck "Declare", c & " " & t & E(), "1.5 2.25"
    t = 3.75: CopyAll c, t, 8: Ck "Declare ByRef", c & E(), "3.75"
    c = "12.34567": Ck "from text", c, "12.3457"
    c = "&H80000000": Ck "&H", c & " " & CCur("&HFFFFFFFFFF"), "-2147483648 1099511627775"
    c = 7: c = "&H7FFFFFFFFFFFFFFF": Ck "&H too large", c & E(), "7 e6"
    Ck "Round trip", CCur(CStr(SMALLEST)) & " " & CCur(CStr(LARGEST)), "-922337203685477.5808 922337203685477.5807"
    Ck "CBool", CBool(0.0001@) & CBool(0@) & " " & CByte(2.5@) & " " & CInt(-1.5@) & " " & CLng(3.5@) & " " & CLngLng(4.5@), "TrueFalse 2 -2 4 4"
    Ck "small text", 0.0001@ & " " & -0.0001@ & " " & -0.5@ & " " & 10.01@ & " " & 0@ & " " & 0.01@, "0.0001 -0.0001 -0.5 10.01 0 0.01"
End Sub

Private Sub Conditions()
    Dim s As String
#If MA = 1.5 Then
    s = s & "a"
#End If
#If MB = 5.5@ And MB > 5 And "5.5" = MB Then
    s = s & "b"
#End If
#If MA & "x" = "1.5x" And -MA = -1.5@ And MA / 0.5@ = 3 And MA * 2.5 = 3.75 Then
    s = s & "c"
#End If
#If BIG > 922337203685477 And 1E+20 > BIG And -BIG - 0.0001@ < -BIG Then
    s = s & "d"
#End If
#If MA \ 1 = 2 And 2.5@ Mod 2 = 0 And (5.5@ And 3) = 2 And Not 0.5@ = -1 Then
    s = s & "e"
#End If
#If 0.0001@ Then
    s = s & "f"
#End If
#If 0@ Then
    s = s & "g"
#End If
#If 0.3@ / 0.1@ = 3 And "0.00015" + 0@ = 0.0002@ And 10@ - "2.5" = 7.5 Then
    s = s & "h"
#End If
    Ck "#If", s, "abcdefh"
End Sub

Private Sub Loops()
    Dim c As Currency, n As Long, t As Currency
    For c = LARGEST - 2 To LARGEST: n = n + 1: Next
    Ck "For to the largest", n & " " & c, "3 922337203685477.5807"
    n = 0
    For c = SMALLEST + 1 To SMALLEST Step -0.5: n = n + 1: Next
    Ck "For to the smallest", n & " " & c, "3 -922337203685477.5808"
    n = 0
    For c = 1 To 2 Step 0
        n = n + 1
        If n = 5 Then Exit For
    Next
    Ck "For Step 0", n, "5"
    For c = 0.01 To 1 Step 0.01: t = t + c: Next
    Ck "sum", t, "50.5"
    t = 0
    For n = 1 To 1000000: t = t + 0.0001@: Next
    Ck "million", t, "100"
    t = 1
    For n = 1 To 100000: t = t * 1.0001@: Next
    Ck "product", t, "20380.2552"
End Sub

Private Function Rate(Optional ByVal C As Currency = 0.25, Optional ByRef D As Currency = 1.5@) As Currency
    Static calls As Currency
    calls = calls + 0.5
    D = D + 1
    Rate = C * D + calls
End Function

Private Sub Adder(ByVal Index As Long)
    Dim i As Long, x As Double
    For i = 1 To 20000
        Totals(Index) = Totals(Index) + CCur(CStr(0.25@ * 0.5@))
        x = Totals(Index) / 3@
        If CCur(x * 3@) <> Totals(Index) Then Totals(Index) = -1000000
    Next
End Sub

Sub Main(): Console.Show
    Dim t(1 To 4) As Thread, i As Long, d As Currency
    Compares
    Values
    Conditions
    Loops
    d = 2
    Ck "Optional", Rate() & " " & Rate(1) & " " & Rate(1, d) & " " & d, "1.125 3.5 4.5 3"
    For i = 1 To 4
        Set t(i) = CallNew Adder(i)
    Next
    For i = 1 To 4: t(i).Wait: Next
    Ck "threads", Totals(1) & " " & Totals(2) & " " & Totals(3) & " " & Totals(4), "2500 2500 2500 2500"
    Console.WriteLine Checks & " checks, " & Failed & " failed"
End Sub
