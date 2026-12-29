Attribute VB_Name = "FractUse"
Option Explicit
' Single and Double where VB6 has no counterpart or needs another file: class members, threads, Declares,
' callbacks, #If, and what goes wrong. Values are checked, so only faults are written.

#Const Ratio = 1 / 4
#Const Whole = 2.5 * 2
#If Ratio = 0.25 And Whole > 4.9 And Not (Ratio > 1.5E0) And -Ratio < 0 And 5000000000 > 1.5 Then
Private Const COND = 1
#Else
Private Const COND = 0
#End If

#Const Half = 1 / 2 & "!"
#If "2.5" * 2 <> 5 Or "5" <> 5 Or -"1" <> -1 Or "a" + "b" <> "ab" Or ("6" And 3) <> 2 Then
fault
#End If
#If Half <> "0.5!" Then
fault
#End If

#If Linux Then
Private Declare Function CSqrt Lib "libm.so.6" Alias "sqrt" (ByVal X As Double) As Double
Private Declare Function CSqrtF Lib "libm.so.6" Alias "sqrtf" (ByVal X As Single) As Single
Private Declare Function CPow Lib "libm.so.6" Alias "pow" (ByVal X As Any, ByVal Y As Double) As Double
Private Declare Function CFrexp Lib "libm.so.6" Alias "frexp" (ByVal X As Double, E As Long) As Double
Private Declare Sub CSort Lib "libc.so.6" Alias "qsort" (Base As Any, ByVal N As LongPtr, ByVal Size As LongPtr, ByVal Cmp As LongPtr)
#Else
Private Declare Function CSqrt Lib "msvcrt" Alias "sqrt" (ByVal X As Double) As Double
Private Declare Function CSqrtF Lib "msvcrt" Alias "sqrtf" (ByVal X As Single) As Single
Private Declare Function CPow Lib "msvcrt" Alias "pow" (ByVal X As Any, ByVal Y As Double) As Double
Private Declare Function CFrexp Lib "msvcrt" Alias "frexp" (ByVal X As Double, E As Long) As Double
Private Declare Sub CSort Lib "msvcrt" Alias "qsort" (Base As Any, ByVal N As LongPtr, ByVal Size As LongPtr, ByVal Cmp As LongPtr)
#End If

Private Type Pair
    A As Single
    B As Double
End Type

' constants get the type that the same expression has at run time (KC: Single, the others Double)
Private Const L3 As Long = 3
Private Const B1C As Byte = 1
Private Const KA As Double = 1! / -3&
Private Const KB As Double = 1! / -L3
Private Const KC As Double = 1! / (7 And 3)
Private Const KD As Double = 1! / (Not 7)
Private Const KE As Double = 1E+38! * -10&
Private Const KF = Not B1C
Private Const KG As Double = 1! / -(3)
Private Const NA As Double = " 2.5 "
Private Const NB As Integer = "&HFFFF"
Private Const NC As Boolean = " true "
Private Const ND = "5" + 1
Private Const NE = "5" * "2" - "1e1"
Private Const NF As Long = "(1,234.5)"
Private Const NG As Single = "1.00000005960464477539063"
Private Const NH = Not "5"
Private Const NI = "5.0" = 5
Private Const NJ = -"-0.0001645554"
Private Const NK As Byte = "255.4"
Private Const NL As Double = "&HFFFFFFFF"
Private Const NM = "a" + "b"
Private Const NN As LongLong = "9223372036854775807.4"
Private Const TA = "a" & 1.5 & 2 & True & 0.1! & 1E+15
Private Const TB As String = 1 / 3
Private Const TC = -1.5E-20 & ""
Private Const TD = 1E+15 & 1234567890123456# & 0.000015 & 100#

Private Checks As Long
Private Fails As Long
Private Done As Long
Private Sums(0 To 7) As Double

Private Sub Ok(ByVal Good As Boolean, ByVal What As String)
    Checks = Checks + 1
    If Not Good Then Fails = Fails + 1: Console.WriteLine "FAIL " & What
End Sub

Private Function CompareD(ByRef A As Double, ByRef B As Double) As Long
    If A < B Then CompareD = -1 Else If A > B Then CompareD = 1
End Function

Private Sub Worker(ByVal Id As Long, ByVal D As Double, S As Single, P As Pair)
    Dim i As Long, x As Double
    For i = 1 To 200000
        x = x + D * S
        If x > 1000 Then x = x - 1000
    Next
    P.B = P.B + P.A
    If P.B <> 0.75 Then x = -1
    Sums(Id) = x
    i = AtomicAdd(Done, 1)
End Sub

Private Function Plus(ByVal A As Double, ByVal B As Single) As Double
    Plus = A + B
End Function

Private Function ErrOf(ByVal Which As Long) As Long
    Dim d As Double, s As Single, z As Double, i As Integer, b As Byte, l As LongLong, inf As Double
    On Error GoTo Failed
    z = 0: d = 1E+308: s = 3E+38
    Select Case Which
    Case 1: d = d * 10
    Case 2: d = 1 / z
    Case 3: d = z / z
    Case 4: s = s * 10
    Case 5: s = d
    Case 6: i = 32767.5
    Case 7: b = -0.51
    Case 8: l = 9.3E+18
    Case 9: l = -9223372036854775808#: d = l: If d <> -9.223372036854775808E+18 Then ErrOf = -1
    Case 10: d = 5 / 0
    Case 11: s = s / z
    Case 12: i = 7.5 \ 0.4
    Case 13: i = 7 Mod 0.5
    Case 14: l = 9223372036854775807#
    Case 15: l = 4.5E+18: If l <> 4500000000000000000 Then ErrOf = -1
    Case 16: d = 1E-300 * 1E-300: If d <> 0 Then ErrOf = -1
    End Select
    Exit Function
Failed:
    ErrOf = Err.Number
End Function

Sub Main(): Console.Show
    Dim o As FrShape, d As Double, s As Single, i As Long, e As Long, p As Pair, v(0 To 4) As Double, k As Long
    Dim a As LongLong, t(0 To 7) As Thread, c As Byte, q As Single
    Ok COND = 1, "#If"
    ' class members
    Set o = New FrShape
    o.Width = 2.5: o.Height = 4: o.Tag = 0.1
    Ok o.Area = 10, "Area": Ok o.Area(0.5) = 5, "Area half": Ok o.Tag = 0.1!, "Tag": Ok o.Height / 8 = 0.5, "Height"
    o.Width = o.Width + 1: Ok o.Width = 3.5, "Width"
    With o
        .Width = .Width * 2: Ok .Width = 7, "With"
    End With
    ' calls outside
    Ok CSqrt(2.25) = 1.5, "sqrt": Ok CSqrt(4) = 2, "sqrt of a whole number": Ok CPow(1.5, 2) = 2.25, "pow As Any"
    q = CSqrtF(6.25): Ok q = 2.5, "sqrtf"
    d = CFrexp(12, e): Ok d = 0.75 And e = 4, "frexp"
    v(0) = 2.5: v(1) = -1: v(2) = 1E+300: v(3) = 0.1: v(4) = -1E-300
    CSort v(0), 5, 8, AddressOf CompareD
    Ok v(0) = -1 And v(1) = -1E-300 And v(2) = 0.1 And v(3) = 2.5 And v(4) = 1E+300, "qsort with a callback"
    Ok Plus(B:=0.5, A:=1) = 1.5, "named"
    ' an infinity from outside goes on
    d = CPow(1E+300, 2): Ok d > 1.7E+308 And d + 1 = d And -d < 0 And d <> 1, "infinity"
    Ok ErrInf(d) = 6, "infinity to a whole number"
    ' errors
    For i = 1 To 16
        e = ErrOf(i)
        Select Case i
        Case 2, 10, 11, 12, 13: k = 11
        Case 9, 15, 16: k = 0
        Case Else: k = 6
        End Select
        Ok e = k, "error " & i & " gave " & e
    Next
    ' whole numbers of 64 bits
    a = 9007199254740993: d = a: Ok d = 9007199254740992#, "LongLong to Double"
    a = 9223372036854774784#: Ok a = 9223372036854774784, "Double to LongLong"
    a = -9223372036854775808#: Ok a = -9223372036854775807 - 1, "smallest"
    a = 5000000000.5 \ 2: Ok a = 2500000000, "\ beyond a Long"
    ' loops to a type's end
    k = 0: For c = 250 To 255: k = k + 1: Next: Ok k = 6 And c = 255, "For to 255"
    k = 0: For c = 2 To 0 Step -1: k = k + 1: Next: Ok k = 3 And c = 0, "For down to 0"
    k = 0: For a = 9223372036854775806 To 9223372036854775807: k = k + 1: Next: Ok k = 2, "For to the last LongLong"
    k = 0: For d = 1E+308 To 1.7E+308 Step 5E+307: k = k + 1: Next: Ok k = 2 And d = 1.5E+308, "For to the last Double"
    ' each thread has its own copies
    s = 0.25: p.A = 0.25: p.B = 0.5
    For i = 0 To 7: Set t(i) = CallNew Worker(i, i + 0.5, s, p): Next
    For i = 0 To 7: t(i).Wait: Next
    Ok Done = 8 And p.B = 0.5, "threads"
    For i = 0 To 7
        d = 0
        For k = 1 To 200000
            d = d + (i + 0.5) * s
            If d > 1000 Then d = d - 1000
        Next
        Ok Sums(i) = d, "sum of thread " & i
    Next
    Ok PickI(2) = 2 And PickI(49) = 2 And PickI(50) = 5 And PickI(100) = 4, "Case of an Integer"
    Ok PickB(255, True) = 22 And PickB(44, False) = 0, "Case of a Byte and a Boolean"
    Ok PickS(2.5, 2) = 1 And PickS(0.1, 2) = 2 And PickS(7, 2) = 3, "Case of a Single"
    Constants
    For i = 0 To 7: Set t(i) = CallNew TextWorker(i): Next
    For i = 0 To 7: t(i).Wait: Next
    For i = 0 To 7: Ok Sums(i) = TextSum(i * 1000), "texts of thread " & i: Next
    Texts
    FromText
    Console.WriteLine Checks & " checks, " & Fails & " failed"
End Sub

' Case compares as = and < do (owner, 2026-12-27), not with the Case value rounded to the test value's type
Private Function PickI(ByVal I As Integer) As Long
    Select Case I
    Case 1.5: PickI = 1
    Case 0 To 49.5: PickI = 2
    Case Is > 1E+10: PickI = 3
    Case 100!: PickI = 4
    Case Else: PickI = 5
    End Select
End Function

Private Function PickB(ByVal B As Byte, ByVal T As Boolean) As Long
    Select Case B
    Case 300#: PickB = 1
    Case Is < -0.5: PickB = 1
    Case 255#: PickB = 2
    End Select
    Select Case T
    Case 5#, 5: PickB = PickB + 10
    Case -1#: PickB = PickB + 20
    End Select
End Function

Private Function PickS(ByVal S As Single, ByVal L As Long) As Long
    Select Case S
    Case L + 0.5: PickS = 1
    Case 0.1: PickS = 2
    Case Is < 1E+300: PickS = 3
    End Select
End Function

Private Sub Constants()
    Dim s1 As Single, l3 As Long, i7 As Integer, b1 As Byte, d As Double
    s1 = 1: l3 = 3: i7 = 7: b1 = 1
    Ok KA = s1 / -l3, "1! / -3&": Ok KB = s1 / -l3, "1! / -L"
    d = s1 / (i7 And 3): Ok KC = d, "1! / (7 And 3)"
    d = s1 / (Not i7): Ok KD = d, "1! / Not"
    s1 = 1E+38: d = s1 * -10&: s1 = 1: Ok KE = d And d < -9E+38, "1E38! * -10&"
    Ok KF = 254 And KF = (Not b1), "Not of a Byte"
    d = s1 / -(3): Ok KG = d, "1! / -(3)"
End Sub

Private Sub Texts()
    Dim d As Double, s As Single, o As FrShape, n As LongLong, b As Boolean, t As String
    d = 1.5: s = 0.1: n = 2: b = True
    Ok TA = "a" & d & n & b & s & 1E+15 And TA = "a1.52True0.11E+15", "text constant"
    d = 1: d = d / 3: Ok TB = CStr(d) And TB = "0.333333333333333", "1/3 as a String constant"
    d = -1.5E-20: Ok TC = d & "" And TC = "-1.5E-20", "-1.5E-20"
    Ok TD = "1E+151.23456789012346E+150.000015100", "text constant 2: " & TD
    Ok Str(5) = " 5" And Str$(-5) = "-5" And Str(0.5) = " .5" And Str(-0.5) = "-.5" And Str(0) = " 0", "Str"
    Ok Str(s) = " .1" And Str(b) = "True" And Str(9223372036854775807) = " 9223372036854775807", "Str of the types"
    Ok Str(Number:=0.1!) = " .1" And Str(10.5) = " 10.5" And Str(1E+20) = " 1E+20", "Str named"
    Set o = New FrShape: o.Width = 0.5: o.Height = 1
    Ok Str(o.Area) = " .5" And o.Area & "" = "0.5", "Str of a property"
    Ok CStr(CPow(1E+300, 2)) = "1.#INF" And CStr(-CPow(1E+300, 2)) = "-1.#INF", "infinity as text"
    t = 2.5: Ok t = "2.5" And Len(t & s) = 6, "to a String variable"
    Ok 12.5 Like "##.#", "Like"
End Sub

Private Function CaseText(ByVal S As String) As Long
    On Error GoTo Failed
    Select Case S
    Case "x": CaseText = 1
    Case 5: CaseText = 2
    Case 6.5 To 7: CaseText = 3
    Case True: CaseText = 4
    End Select
    Exit Function
Failed:
    CaseText = Err.Number
End Function

Private Function CaseNumber(ByVal N As Integer, ByVal S As String) As Long
    Select Case N
    Case S: CaseNumber = 1
    Case Is > "10.5": CaseNumber = 2
    End Select
End Function

Private Sub FromText()
    Dim s As String, d As Double, f As Single, i As Integer, a(0 To 3) As Long, n As LongLong, b As Boolean, k As Long
    Ok NA = 2.5 And NB = -1 And NC = True And ND = 6 And NE = 0 And NF = -1234, "constants from text"
    s = "1.00000005960464477539063": f = s: Ok f = NG And f > 1, "a Single rounded once"
    s = "-0.0001645554": Ok NJ = -s And NJ = 0.0001645554, "-text"
    s = "5": Ok NH = Not s And NI And NK = 255 And NL = -1 And NM = "ab" And NN = 9223372036854775807, "constants from text 2"
    Ok CaseText("x") = 1 And CaseText("5.0") = 2 And CaseText("6.7") = 3 And CaseText("1") = 4 And CaseText("y") = 13, "Case of a String"
    Ok CaseNumber(5, "5.0") = 1 And CaseNumber(11, "1") = 2 And CaseNumber(10, "1") = 0, "Case with a String"
    a("2") = "7": Ok a(2) = 7 And a("1" + 1) = 7, "index and element"
    Ok CBool(" True ") And Not CBool("#false#") And Not CBool("0.0"), "CBool"
    k = 0: For d = "0.5" To "2" Step "0.5": k = k + 1: Next: Ok k = 4, "For with Strings"
    If s Then b = True
    Ok b, "If String"
    n = "9223372036854775807": Ok n = 9223372036854775807 And "5000000000" \ 2 = 2500000000, "LongLong"
    Ok CSqrt("6.25") = 2.5 And Str("12") = " 12" And Val("1.5 kg") = 1.5, "arguments"
    Ok CDbl(ChrW(&HFF11) & "." & ChrW(&HFF15)) = 1.5, "full-width digits"
    Dim fx As String * 4
    fx = "12": n = fx + 1: Ok n = 13 And fx * 2 = 24, "fixed-length String"
    b = False: fx = "True": If fx Then b = True
    Ok b, "If fixed-length String"
    d = "1" & String(900, "0") & "E-900": Ok d = 1, "long text"
    d = "9007199254740993." & String(900, "0") & "1": Ok d = 9007199254740994#, "past 800 digits"
    d = "9007199254740993." & String(900, "0"): Ok d = 9007199254740992#, "half to even"
End Sub

Private Function TextSum(ByVal First As Long) As Long
    Dim i As Long, d As Double
    For i = 1 To 20000
        d = (First + i) / 7
        TextSum = TextSum + Len(CStr(d)) + Len(d & "")
        If Abs2(CDbl(CStr(d)) - d) > 0.00000001 Then TextSum = -1000000000
    Next
End Function

Private Function Abs2(ByVal D As Double) As Double
    If D < 0 Then Abs2 = -D Else Abs2 = D
End Function

Private Sub TextWorker(ByVal Id As Long)
    Sums(Id) = TextSum(Id * 1000)
End Sub

Private Function ErrInf(ByVal D As Double) As Long
    Dim i As LongLong
    On Error Resume Next
    i = D
    ErrInf = Err.Number
End Function
