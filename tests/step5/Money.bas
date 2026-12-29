Attribute VB_Name = "Money"
Option Explicit
' Currency: VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m99-currency holds VB6's). VB6 writes and reads numbers as text with the PC's
' decimal character, UBE always with ".": T and U hide that.

Private Type OneCur
    V As Currency
End Type
Private Type OneDouble
    V As Double
End Type
Private Type OneSingle
    V As Single
End Type
Private Type OneLong
    L As Long
End Type
Private Type TwoLongs
    Lo As Long
    Hi As Long
End Type
Private Type FourInts
    A As Integer
    B As Integer
    C As Integer
    D As Integer
End Type
Private Type Mixed
    B As Byte
    C As Currency
    I As Integer
    A(1 To 3) As Currency
End Type

Private Const KA As Currency = 1.23455
Private Const KB = 2.5@
Private Const KC = 1.5@ + 0.25@
Private Const KD = 1.5@ * 3
Private Const KE = 10@ / 4
Private Const KF As Integer = 2.5@
Private Const KG As Boolean = 0.0001@
Private Const KH = 0.1@ = 0.1
Private Const KI = -KB
Private Const KJ = 1.2345@ * 0.0005@
Private Const KK = 0.03125 + 0.0001@
Private Const KL = 7.5@ \ 2
Private Const KM = 7.5@ Mod 2
Private Const KN = 1.5@ * 0.5
Private Const KO = Not 5.5@
Private Const KP = "x" & 1.5@ & -0.0001@
Private Const KQ As Double = 0.3@
Private Const KR As Single = 0.3@
Private Const KS = 0.03125@
Private Const KT = 2 > 1.9999@
Private Const KU = 0@ = 0.00001

Private Seed As Long
Private ModC As Currency

#If 1.5 > 1 Then
Private Const IFA = 1
#Else
Private Const IFA = 0
#End If

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

' A number's text with "." for the decimal character.
Private Function T(ByVal S As String) As String
    Dim i As Long
    i = InStr(S, ",")
    If i > 0 Then Mid$(S, i, 1) = "."
    T = S
End Function

' A text for reading: "." made the PC's decimal character.
Private Function U(ByVal S As String) As String
#If UBE Then
    U = S
#Else
    Dim i As Long
    i = InStr(S, ".")
    If i > 0 Then Mid$(S, i, 1) = ","
    U = S
#End If
End Function

Private Function E() As String
    If Err.Number <> 0 Then E = " e" & Err.Number
    Err.Clear
End Function

Private Function DB(ByVal D As Double) As String
    Dim x As OneDouble, y As TwoLongs
    x.V = D
    LSet y = x
    DB = y.Hi & "/" & y.Lo
End Function

Private Function SB(ByVal S As Single) As String
    Dim x As OneSingle, y As OneLong
    x.V = S
    LSet y = x
    SB = CStr(y.L)
End Function

Private Function Rn() As Long
    Seed = (Seed * 1103 + 12345) Mod 65536
    Rn = Seed
End Function

Private Function RI() As Integer
    Dim h As Long
    h = Rn() \ 16
    RI = (h * 16 + Rn() \ 4096) - 32768
End Function

' A random Currency of 1 to 4 words.
Private Function RC(ByVal Words As Long) As Currency
    Dim x As FourInts, y As OneCur, f As Integer
    If Rn() >= 32768 Then f = -1
    x.A = RI()
    x.B = f: x.C = f: x.D = f
    If Words > 1 Then x.B = RI()
    If Words > 2 Then x.C = RI()
    If Words > 3 Then x.D = RI()
    LSet y = x
    RC = y.V
End Function

' A random Double from 2^-Lo up to 2^Hi; Short: few digits, so that halves come up.
Private Function RD(ByVal Lo As Long, ByVal Hi As Long, ByVal Short As Boolean) As Double
    Dim x As FourInts, y As OneDouble, n As Long
    If Not Short Then x.A = RI(): x.B = RI(): x.C = RI()
    n = (1023 + Lo + (Rn() \ 16) Mod (Hi - Lo)) * 16 + Rn() \ 4096
    x.D = n
    LSet y = x
    If Rn() >= 32768 Then y.V = -y.V
    RD = y.V
End Function

Private Function Twice(ByVal C As Currency) As Currency
    Twice = C * 2
End Function

Private Sub AddTo(ByRef C As Currency, ByVal D As Currency)
    C = C + D
End Sub

Private Function Opt(Optional ByVal C As Currency = 1.23455, Optional ByVal D As Currency) As String
    Opt = T(C) & " " & T(D)
End Function

Private Sub Constants()
    Dim i As Integer, b As Boolean
    W "consts " & T(KA) & " " & T(KB) & " " & T(KC) & " " & T(KD) & " " & T(KE) & " " & KF & " " & KG & " " & KH
    W "consts " & T(KI) & " " & T(KJ) & " " & T(KK) & " " & KL & " " & KM & " " & T(KN) & " " & KO
    W "consts " & DB(KQ) & " " & SB(KR) & " " & T(KS) & " " & KT & " " & KU & " " & IFA
    W "literals " & T(1.5@) & " " & T(100@) & " " & T(1.23456@) & " " & T(1000@) & " " & T(1.00005@) & " " & T(0.5@) & " " & T(150@)
    W "halves " & T(0.00005@) & " " & T(0.00015@) & " " & T(-0.00025@) & " " & T(0.000250001@) & " " & T(0.000249999@)
    W "edges " & T(922337203685477.5807@) & " " & T(-922337203685477.5807@) & " " & T(-922337203685477.5807@ - 0.0001@)
End Sub

Private Sub Plain()
    Dim c As Currency, d As Currency, x As Double, f As Single, i As Integer, l As Long, b As Boolean, y As Byte
    Dim m As Mixed, a() As Currency, s As String, n As Long
    On Error Resume Next
    c = 2.5: d = 0.1
    W "c+d " & T(c + d) & " c-d " & T(c - d) & " c*d " & T(c * d) & " c/d " & T(c / d) & " c\2 " & (c \ 2) & " c Mod 2 " & (c Mod 2)
    W "c+1 " & T(c + 1) & " c+1& " & T(c + 1&) & " c+1.5 " & T(c + 1.5) & " c+1.5! " & T(c + 1.5!) & " c+True " & T(c + True) & " c*c " & T(c * c) & " -c " & T(-c)
    W "1-c " & T(1 - c) & " 1.5-c " & T(1.5 - c) & " 1.5!-c " & T(1.5! - c) & " True-c " & T(True - c) & " 3*c " & T(3 * c) & " 3/c " & T(3 / c)
    c = 10: d = 3: W "10/3 " & T(c / d) & " " & T(c / 3) & " " & T(c / 3!) & " " & T(1 / d) & " " & DB(c / d)
    c = c / 3: W "c=c/3 " & T(c)
    x = 0.33333: f = 0.33333: c = 3
    W "3*0.33333 " & T(c * x) & " " & T(c * f) & " " & T(x * c) & " " & T(f * c)
    x = 0.03125: d = 0.0001: W "convert first " & T(d + x) & " " & T(x + d) & " " & T(d - x) & " " & T(x - d)
    f = 0.03125: W "convert first ! " & T(d + f) & " " & T(f - d)
    x = 0.00005: d = 1: W "1+0.00005 " & T(d + x): x = 0.00015: W "1+0.00015 " & T(d + x) & " " & T(d - x)
    c = 0.0001: b = c: W "b " & b & " " & CBool(c) & " " & CBool(0@) & " " & (Not c) & " " & (c And 3) & " " & (5.5@ And 3) & " " & (5.5@ Or 1) & " " & (Not 5.5@)
    If c Then W "If 0.0001 True" Else W "If 0.0001 False"
    c = 0: If c Then W "If 0 True" Else W "If 0 False"
    c = True: W "True " & T(c): c = CCur(False): W "False " & T(c)
    y = 200: c = y: W "Byte " & T(c) & " " & T(c + y) & " " & T(y * 1.5@)
    ModC = 1.5: AddTo ModC, 2.25: W "ByRef " & T(ModC): ModC = Twice(ModC): W "Twice " & T(ModC) & " " & T(Twice(1.00005))
    AddTo (ModC), 1: W "copy " & T(ModC)
    W "Opt " & Opt() & " " & Opt(2.25) & " " & Opt(, 3)
    m.B = 7: m.C = 1.25: m.I = 9: m.A(2) = 2.5: m.A(3) = m.C * m.A(2)
    W "Type " & m.B & " " & T(m.C) & " " & m.I & " " & T(m.A(1)) & " " & T(m.A(2)) & " " & T(m.A(3)) & " " & LenB(m) & " " & Len(c)
    ReDim a(0 To 3): a(1.5) = 5: a(2.5@) = a(2) + 1: W "array " & T(a(0)) & " " & T(a(2)) & " " & T(a(3)) & " " & T(a(1.5@))
    s = c: W "s " & T(s): s = 1.5@: W "s " & T(s) & " " & T("x" & 1.5@ & "y") & " " & T(CStr(-0.0001@))
    W "Str " & T(Str(1.5@)) & "|" & T(Str(-0.0001@)) & "|" & Str(0@) & "|" & Str(12@) & "|" & T(Str(0.5@))
    W "Len " & Len(T(CStr(123.456@)))
End Sub

Private Sub Whole(ByVal C As Currency)
    Dim i As Integer, l As Long, y As Byte, r As String
    On Error Resume Next
    r = T(C) & ": "
    y = 1: y = C: r = r & y & E() & " "
    i = 1: i = C: r = r & i & E() & " "
    l = 1: l = C: r = r & l & E() & " "
    r = r & CInt(C) & E() & " "
    r = r & (C \ 1) & E() & " " & (C Mod 3) & E()
    W r & " " & DB(C) & " " & SB(C) & " " & T(C * 3) & E() & " " & T(-C) & E()
End Sub

Private Sub FromDouble(ByVal X As Double)
    Dim c As Currency, f As Single, r As String
    On Error Resume Next
    c = 1: c = X: r = DB(X) & " " & T(c) & E()
    c = 1: c = CCur(X): r = r & " " & T(c) & E()
    c = 1: c = 1@ + X: r = r & " " & T(c) & E()
    f = X: c = 1: c = f: r = r & " " & T(c) & E()
    W r
End Sub

Private Function CmpC(ByVal A As Currency, ByVal B As Currency) As String
    CmpC = Abs3(A = B) & Abs3(A <> B) & Abs3(A < B) & Abs3(A > B) & Abs3(A <= B) & Abs3(A >= B)
End Function

Private Function Abs3(ByVal B As Boolean) As String
    If B Then Abs3 = "T" Else Abs3 = "F"
End Function

Private Sub CmpD(ByVal A As Currency, ByVal B As Double)
    Dim f As Single, l As Long, r As String
    On Error Resume Next
    r = T(A) & " vs " & DB(B) & ": " & Abs3(A = B) & Abs3(A <> B) & Abs3(A < B) & Abs3(A > B) & Abs3(A <= B) & Abs3(A >= B)
    r = r & " " & Abs3(B = A) & Abs3(B <> A) & Abs3(B < A) & Abs3(B > A) & Abs3(B <= A) & Abs3(B >= A)
    f = B
    r = r & " " & Abs3(A = f) & Abs3(A < f) & Abs3(f < A) & E()
    l = 0: l = B: E
    r = r & " " & Abs3(A = l) & Abs3(A < l) & Abs3(l < A) & E()
    W r
End Sub

Private Sub Texts(ByVal S As String)
    Dim c As Currency, r As String, b As Boolean
    On Error Resume Next
    r = S & ": ": S = U(S)
    c = 1: c = S: r = r & T(c) & E()
    c = 1: c = CCur(S): r = r & " " & T(c) & E()
    c = 1: c = S + 0@: r = r & " + " & T(c) & E()
    c = 1: c = 0@ - S: r = r & " - " & T(c) & E()
    c = 1: c = S * 1@: r = r & " * " & T(c) & E()
    b = False: b = (S = 0.0001@): r = r & " = " & b & E()
    b = False: b = (S > 0.0001@): r = r & " > " & b & E()
    b = False: b = (0.0002@ >= S): r = r & " >= " & b & E()
    W r
End Sub

Private Sub Loops()
    Dim c As Currency, n As Long, r As String, i As Integer
    On Error Resume Next
    For c = 0 To 1 Step 0.25: r = r & " " & T(c): Next
    W "for" & r & " end " & T(c): r = ""
    For c = 1 To 0.5 Step -0.1: r = r & " " & T(c): Next
    W "for" & r & " end " & T(c): r = ""
    For c = 1.5 To 4: r = r & " " & T(c): Next
    W "for" & r & " end " & T(c): r = ""
    For c = 0 To 0.001 Step 0.0001: n = n + 1: Next
    W "for n " & n & " end " & T(c)
    For c = 3 To 1: n = 99: Next
    W "for none " & T(c) & " " & n
    For i = 0.5@ To 3.5@ Step 1.5@: r = r & " " & i: Next
    W "for i" & r & " end " & i
    c = 2.5
    Select Case c
    Case 1, 2: W "case 1, 2"
    Case 2.6 To 3: W "case 2.6 to 3"
    Case Is > 2.4999@: W "case > 2.4999"
    Case Else: W "case else"
    End Select
    Select Case 5
    Case 4.9999@: W "case 4.9999"
    Case 5@: W "case 5"
    End Select
    Select Case 0.1
    Case 0.1@: W "case 0.1"
    Case Else: W "case else"
    End Select
End Sub

Private Sub Errors()
    Dim c As Currency, d As Currency, x As Double, l As Long
    On Error Resume Next
    d = 922337203685477.5807@
    c = 7: c = d + 0.0001@: W "max+ " & T(c) & E()
    c = 7: c = -d - 0.0002@: W "min- " & T(c) & E()
    c = 7: c = -d - 0.0001@: W "min " & T(c) & E(): d = c
    c = 7: c = -d: W "-min " & T(c) & E()
    c = 7: c = d * 2: W "min*2 " & T(c) & E()
    c = 7: c = d * -1: W "min*-1 " & T(c) & E()
    c = 7: c = d * 1@: W "min*1@ " & T(c) & E()
    c = 7: c = d * -1@: W "min*-1@ " & T(c) & E()
    d = 0
    x = 7: x = 1@ / d: W "1/0 " & T(x) & E()
    x = 7: x = d / d: W "0/0 " & T(x) & E()
    l = 7: l = 5@ \ d: W "5\0 " & l & E()
    l = 7: l = 5@ Mod d: W "5 Mod 0 " & l & E()
    l = 7: l = 5@ \ 0.5@: W "5\0.5 " & l & E()
    x = 1E+20: d = 1
    c = 7: c = d + x: W "1+1E20 " & T(c) & E()
    x = d * x: W "1*1E20 " & T(x) & E()
End Sub

Sub Main(): Console.Show
    Dim i As Long, a As Currency, b As Currency, r As String, x As Double, f As Single, k As Long, c As Currency
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Seed = 4711
    Constants
    Plain
    Loops
    Errors
    Whole 0.5@: Whole 1.5@: Whole 2.5@: Whole -0.5@: Whole -1.5@: Whole -2.5@: Whole 0.4999@: Whole 0.5001@: Whole -0.5001@
    Whole 255.4999@: Whole 255.5@: Whole 32767.5@: Whole -32768.5@: Whole -32768.5001@: Whole 2147483647.4999@
    Whole 0.1@: Whole 0.7@: Whole 1234.5678@: Whole -999999.9999@
    FromDouble 1.23455: FromDouble 1.23465: FromDouble 0.00005: FromDouble 0.00015: FromDouble -0.00005: FromDouble 0.03125: FromDouble 0.09375
    FromDouble 922337203685477#: FromDouble 922337203685477.5: FromDouble 922337203685477.5807: FromDouble -922337203685477.5807: FromDouble 922337203685478#
    FromDouble 1E-300: FromDouble 1E+20: FromDouble -1E+300: FromDouble 0
    CmpD 0@, 0.00001: CmpD 0.0001@, 0.00005: CmpD 0.0001@, 0.00015: CmpD 0.1@, 0.1: CmpD 0.3@, 0.1 + 0.2: CmpD 1@, 1E+20: CmpD 1@, -1E+20
    CmpD 922337203685477.5807@, 922337203685477.5807: CmpD 2@, 2: CmpD 1.9999@, 2: CmpD -2.0001@, -2: CmpD 214748.3647@, 2147483647
    Texts "0.00005": Texts "0.00015": Texts "0.00025": Texts "0.00035": Texts "0.0001": Texts "0.000050000000000000001": Texts "1E-4"
    Texts "922337203685477.5807": Texts "922337203685477.58075": Texts "-922337203685477.5808": Texts "-922337203685477.58085"
    Texts "1E20": Texts "abc": Texts "": Texts " 12 ": Texts "&H10": Texts "&HFFFFFFFF": Texts "(5)": Texts "1E400": Texts "0.000149999999999999999"
    For i = 1 To 400
        a = RC((i Mod 4) + 1): b = RC(((i \ 4) Mod 4) + 1)
        r = T(a) & " " & T(b) & ": "
        r = r & CmpC(a, b)
        W r
        W " " & Ops(a, b)
        x = a
        f = a
        W " " & DB(x) & " " & SB(f)
    Next
    For i = 1 To 400
        FromDouble RD(-16, 50, (i And 1) = 0)
        x = RD(-16, 20, (i And 1) = 0)
        a = RC((i Mod 2) + 1)
        W " " & DB(x) & " " & T(a) & " " & T(a + x) & " " & T(x - a) & " " & DB(a * x) & " " & DB(x * a) & " " & DB(a / x) & " " & DB(x / a)
    Next
    W "done"
#If UBE Then
#Else
    Close #1
#End If
End Sub

Private Function Ops(ByVal A As Currency, ByVal B As Currency) As String
    Dim c As Currency, x As Double, r As String, l As Long, i As Integer
    On Error Resume Next
    c = 7: c = A + B: r = T(c) & E()
    c = 7: c = A - B: r = r & " " & T(c) & E()
    c = 7: c = A * B: r = r & " " & T(c) & E()
    l = 7: l = A: r = r & " " & l & E()
    i = 7: i = B: r = r & " " & i & E()
    c = 7: c = A * i: r = r & " " & T(c) & E()
    x = A / B: r = r & " " & DB(x) & E()
    Ops = r
End Function
