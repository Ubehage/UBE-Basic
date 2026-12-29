Attribute VB_Name = "Fract"
Option Explicit
' Single and Double: VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m91-fractions holds VB6's). A value is written as the bits of its Double or Single,
' in one or two Longs. Each value comes from one operation: VB6 keeps longer expressions in 80 bits.

Private Type TwoLongs
    Lo As Long
    Hi As Long
End Type
Private Type OneDouble
    V As Double
End Type
Private Type OneLong
    L As Long
End Type
Private Type OneSingle
    V As Single
End Type
Private Type Mixed
    B As Byte
    D As Double
    S As Single
    I As Integer
    A(1 To 3) As Single
End Type

Private Const CD As Double = 0.1
Private Const CS As Single = 0.1
Private Const CX = 1.5 * 2.25
Private Const CQ = 1 / 3
Private Const CI As Integer = 2.5
Private Const CJ As Long = 3.5
Private Const CB As Boolean = 0.5
Private Const CW As Double = 7
Private Const CM = -0.75
Private Const CC = 0.1 < 0.2
Private Const CN As Single = 16777217

Private DV(0 To 11) As Double
Private SV(0 To 9) As Single
Private ModD As Double
Private ModS As Single

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function DB(ByVal D As Double) As String
    Dim x As OneDouble, y As TwoLongs
    x.V = D
    LSet y = x
    DB = y.Hi & "," & y.Lo
End Function

Private Function SB(ByVal S As Single) As String
    Dim x As OneSingle, y As OneLong
    x.V = S
    LSet y = x
    SB = "s" & y.L
End Function

Private Sub Literals()
    W "lit 1.5 " & DB(1.5)
    W "lit .5 " & DB(0.5)
    W "lit 1E3 " & DB(1000#)
    W "lit 1.5E-10 " & DB(0.00000000015)
    W "lit 0.1 " & DB(0.1)
    W "lit 5! " & SB(5!)
    W "lit 0.1! " & SB(0.1!)
    W "lit big " & DB(1.79769313486231E+308)
    W "lit small " & DB(2.2250738585072E-308)
    W "lit whole " & DB(12345678901234567890#)
    W "lit -0.1 " & DB(-0.1)
    W "lit 0.0001645554 " & DB(0.0001645554)
    W "const " & DB(CD) & " " & SB(CS) & " " & DB(CX) & " " & DB(CQ)
    W "const " & CI & " " & CJ & " " & CInt(CB) & " " & DB(CW) & " " & DB(CM) & " " & CInt(CC) & " " & SB(CN)
End Sub

Private Sub Fill()
    DV(0) = 0: DV(1) = 1: DV(2) = -1: DV(3) = 0.1: DV(4) = 1 / 3: DV(5) = 2.5
    DV(6) = 1E+308: DV(7) = -1E+308: DV(8) = 1E-200: DV(9) = 12345.678: DV(10) = -3: DV(11) = 9007199254740993#
    SV(0) = 0: SV(1) = 1: SV(2) = -1.5: SV(3) = 0.1: SV(4) = 1 / 3: SV(5) = 3E+38
    SV(6) = 16777216: SV(7) = -3E+38: SV(8) = 1E-20: SV(9) = 1234.567
End Sub

Private Sub Doubles()
    Dim i As Long, j As Long, r As Double, op As Long, t As String
    On Error Resume Next
    For i = 0 To 11
        For j = 0 To 11
            t = "d" & i & "," & j
            For op = 1 To 4
                Err.Clear
                r = 0
                Select Case op
                Case 1: r = DV(i) + DV(j)
                Case 2: r = DV(i) - DV(j)
                Case 3: r = DV(i) * DV(j)
                Case 4: r = DV(i) / DV(j)
                End Select
                If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & DB(r)
            Next
            W t & " " & CInt(DV(i) = DV(j)) & CInt(DV(i) <> DV(j)) & CInt(DV(i) < DV(j)) & CInt(DV(i) > DV(j)) & CInt(DV(i) <= DV(j)) & CInt(DV(i) >= DV(j))
        Next
    Next
End Sub

Private Sub Singles()
    Dim i As Long, j As Long, r As Single, op As Long, t As String
    On Error Resume Next
    For i = 0 To 9
        For j = 0 To 9
            t = "s" & i & "," & j
            For op = 1 To 4
                Err.Clear
                r = 0
                Select Case op
                Case 1: r = SV(i) + SV(j)
                Case 2: r = SV(i) - SV(j)
                Case 3: r = SV(i) * SV(j)
                Case 4: r = SV(i) / SV(j)
                End Select
                If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & SB(r)
            Next
            W t & " " & CInt(SV(i) = SV(j)) & CInt(SV(i) <> SV(j)) & CInt(SV(i) < SV(j)) & CInt(SV(i) > SV(j)) & CInt(SV(i) <= SV(j)) & CInt(SV(i) >= SV(j))
        Next
    Next
End Sub

Private Sub MixedTypes()
    Dim i As Integer, l As Long, b As Byte, o As Boolean, s As Single, d As Double, r As Double, q As Single
    i = 3: l = 16777217: b = 200: o = True: s = 0.1: d = 0.1
    r = i / b: W "i/b " & DB(r)
    r = l / i: W "l/i " & DB(r)
    r = 10 / 4: W "10/4 " & DB(r)
    r = s + l: W "s+l " & DB(r)
    r = l * s: W "l*s " & DB(r)
    r = s / l: W "s/l " & DB(r)
    q = s + i: W "s+i " & SB(q)
    q = s * b: W "s*b " & SB(q)
    q = s / i: W "s/i " & SB(q)
    q = o - s: W "o-s " & SB(q)
    r = d + i: W "d+i " & DB(r)
    r = d - l: W "d-l " & DB(r)
    r = o * d: W "o*d " & DB(r)
    r = s * d: W "s*d " & DB(r)
    r = -d: W "-d " & DB(r)
    q = -s: W "-s " & SB(q)
    d = 0: r = -d: W "-0 " & DB(r)
    d = 0.1
    W "s=d " & CInt(s = d) & CInt(s < d) & CInt(s >= d) & CInt(d = s) & CInt(s = 0.1) & CInt(d <> s)
    W "s=1E300 " & CInt(s < 1E+300) & CInt(1E+300 > s) & CInt(s = 1E+300)
    s = 16777216
    W "s=l " & CInt(s = l) & CInt(s < l) & CInt(l > s)
    s = 3: d = 3
    W "s=i " & CInt(s = i) & CInt(d = i) & CInt(i >= s) & CInt(b > s) & CInt(d < b) & CInt(o < s)
    d = 6.5: s = 7.5
    W "logic " & (d And 3) & " " & (d Or 1) & " " & (d Xor 3) & " " & (Not d) & " " & (s And 12) & " " & (d Eqv 3) & " " & (d Imp 3)
    W "whole " & (d \ 2) & " " & (d Mod 4) & " " & (s \ 3) & " " & (19 Mod 6.7) & " " & (-7.5 \ 2) & " " & (-7.5 Mod 3)
End Sub

Private Sub Conversions()
    Dim v(0 To 23) As Double, k As Long, t As String, b As Byte, i As Integer, l As Long, s As Single, o As Boolean
    v(0) = 0.5: v(1) = 1.5: v(2) = 2.5: v(3) = 254.5: v(4) = 255.5: v(5) = -0.5: v(6) = -0.6: v(7) = 32767.5
    v(8) = 32767.49: v(9) = -32768.5: v(10) = -32768.51: v(11) = 2147483647.5: v(12) = -2147483648.5
    v(13) = 2147483647.49: v(14) = 10000000000#: v(15) = 1E+39: v(16) = -1E+39: v(17) = 1E-60: v(18) = 0
    v(19) = 0.49999999999999994: v(20) = -1.5: v(21) = 3.40282356E+38: v(22) = 16777217: v(23) = 1E-40
    On Error Resume Next
    For k = 0 To 23
        t = "c" & k
        Err.Clear: b = CByte(v(k)): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & b
        Err.Clear: i = CInt(v(k)): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & i
        Err.Clear: l = CLng(v(k)): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & l
        Err.Clear: s = CSng(v(k)): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & SB(s)
        Err.Clear: o = CBool(v(k)): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & CInt(o)
        Err.Clear: b = v(k): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & b
        Err.Clear: i = v(k): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & i
        Err.Clear: l = v(k): If Err.Number <> 0 Then t = t & " e" & Err.Number Else t = t & " " & l
        W t
    Next
    s = 2.5: i = s: l = CLng(s): W "single " & i & " " & l & " " & DB(s) & " " & DB(CDbl(0.1!))
    l = 16777217: s = l: W "long " & SB(s) & " " & DB(l) & " " & DB(CDbl(l))
    b = 255: s = b: W "byte " & SB(s) & " " & DB(b)
    o = True: s = o: W "bool " & SB(s) & " " & DB(o) & " " & DB(CDbl(True))
End Sub

Private Sub Loops()
    Dim d As Double, s As Single, i As Integer, n As Long, l As Long, e As Double
    For d = 0 To 1 Step 0.25: n = n + 1: Next
    W "for .25 " & n & " " & DB(d)
    n = 0: For d = 1 To 0 Step -0.125: n = n + 1: Next
    W "for down " & n & " " & DB(d)
    n = 0: For s = 0.5 To 3: n = n + 1: Next
    W "for single " & n & " " & SB(s)
    n = 0: For i = 0.5 To 3.5: n = n + 1: Next
    W "for int " & n & " " & i
    n = 0: For i = 1.5 To 9 Step 1.5: n = n + 1: Next
    W "for step " & n & " " & i
    n = 0: For l = 5.5 To 0.5 Step -2.5: n = n + 1: Next
    W "for long " & n & " " & l
    n = 0: For d = 1 To 0: n = n + 1: Next
    W "for none " & n & " " & DB(d)
    e = 3: n = 0: For d = 1 To e: e = 10: n = n + 1: Next
    W "for end " & n & " " & DB(d)
    n = 0: d = 2.5
    Do While d: n = n + 1: d = d - 0.5: Loop
    W "while " & n
    If 0.1 Then W "if yes"
    If d Then W "if wrong" Else W "if no"
End Sub

Private Function Pick(ByVal D As Double) As String
    Select Case D
    Case 0.1: Pick = "a"
    Case 1 To 2.5: Pick = "b"
    Case Is > 10000000000#: Pick = "c"
    Case -3, 7: Pick = "d"
    Case Else: Pick = "else"
    End Select
End Function

Private Function PickS(ByVal S As Single) As String
    Select Case S
    Case 0.1: PickS = "a"
    Case 1.1 To 2: PickS = "b"
    Case Else: PickS = "else"
    End Select
End Function

Private Function PickI(ByVal I As Integer) As String
    Select Case I
    Case 1.5: PickI = "a"
    Case 1.9 To 2.1: PickI = "b"
    Case Is > 2.5: PickI = "c"
    Case Else: PickI = "else"
    End Select
End Function

Private Sub Selects()
    W "pick " & Pick(0.1) & Pick(1) & Pick(2.5) & Pick(2.6) & Pick(1E+20) & Pick(-3) & Pick(7)
    W "pick " & PickS(0.1) & PickS(1.1) & PickS(2) & PickS(2.1)
    W "pick " & PickI(1) & PickI(2) & PickI(3)
End Sub

Private Sub Change(ByRef D As Double, ByRef S As Single)
    D = D * 2
    S = S / 2
End Sub

Private Function Half(ByVal D As Double, Optional ByVal By As Double = 0.5, Optional ByRef S As Single = 1.5) As Double
    Half = D * By
    S = S + 1
    Half = Half + S
End Function

Private Function AsSingle(ByVal D As Double) As Single
    AsSingle = D
End Function

Private Function Kept() As Double
    Static t As Double
    t = t + 0.5
    Kept = t
End Function

Private Sub Places()
    Dim d As Double, s As Single, a() As Double, m As Mixed, n As Mixed, i As Long
    d = 1.25: s = 5
    Change d, s
    W "byref " & DB(d) & " " & SB(s)
    Change 3.5, 2.5
    W "half " & DB(Half(3)) & " " & DB(Half(3, 0.25)) & " " & DB(Half(3, 2, s)) & " " & SB(s)
    W "single " & SB(AsSingle(0.1)) & " " & DB(AsSingle(0.1))
    i = Kept: W "static " & DB(Kept())
    ReDim a(1 To 3)
    For i = 1 To 3: a(i) = i / 4: Next
    a(2) = a(1) + a(3)
    ReDim Preserve a(1 To 4)
    W "array " & DB(a(2)) & " " & DB(a(4))
    m.B = 1: m.D = 0.1: m.S = 0.1: m.I = 2.5: m.A(3) = 7.5
    n = m
    n.D = n.D + 1
    W "type " & DB(m.D) & " " & DB(n.D) & " " & SB(n.S) & " " & n.I & " " & SB(n.A(3)) & " " & Len(n) & " " & Len(d) & " " & Len(s)
    ModD = 2.5: ModS = ModD
    W "module " & DB(ModD) & " " & SB(ModS)
End Sub

Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Fill
    Literals
    Doubles
    Singles
    MixedTypes
    Conversions
    Loops
    Selects
    Places
    W "done"
#If UBE Then
#Else
    Close #1
#End If
End Sub
