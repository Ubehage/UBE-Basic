Attribute VB_Name = "Powers"
Option Explicit
' ^, Exp and Log: VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m101-powers holds VB6's). Every number is printed as the two halves of its bits.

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
Private Seed As Long

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function T(ByVal S As String) As String
    Dim i As Long
    i = InStr(S, ",")
    If i > 0 Then Mid$(S, i, 1) = "."
    T = S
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

Private Function RD(ByVal Lo As Long, ByVal Hi As Long, ByVal Short As Boolean) As Double
    Dim x As FourInts, y As OneDouble, n As Long
    If Not Short Then x.A = RI(): x.B = RI(): x.C = RI()
    n = (1023 + Lo + (Rn() \ 16) Mod (Hi - Lo)) * 16 + Rn() \ 4096
    x.D = n
    LSet y = x
    If Rn() >= 32768 Then y.V = -y.V
    RD = y.V
End Function

Private Sub P(ByVal X As Double, ByVal Y As Double)
    Dim r As Double
    On Error Resume Next
    r = -77
    r = X ^ Y
    W "^ " & DB(X) & " " & DB(Y) & " " & DB(r) & E()
End Sub

Private Sub L(ByVal X As Double)
    Dim r As Double, q As Double
    On Error Resume Next
    r = -77
    r = Exp(X)
    q = -77
    W "x " & DB(X) & " " & DB(r) & E()
    q = Log(X)
    W "l " & DB(X) & " " & DB(q) & E()
End Sub

Private Sub Kinds()
    Dim b As Byte, i As Integer, g As Long, s As Single, d As Double, c As Currency, z As String, o As Boolean
    On Error Resume Next
    b = 3: i = -2: g = 5: s = 1.5: d = 0.1: c = 2.5: z = "4": o = True
    W "kinds " & T1(b ^ b) & T1(i ^ b) & T1(b ^ i) & T1(g ^ s) & T1(s ^ s) & T1(c ^ 2) & T1(c ^ c) & T1(d ^ g) & T1(z ^ 2) & T1(2 ^ z) & T1(o ^ 2) & T1(o ^ 3) & T1(2 ^ o)
    W "order " & T1(2 ^ 3 ^ 2) & T1(-2 ^ 2) & T1(2 ^ -1) & T1(2 ^ -1 ^ 2) & T1(2 * 3 ^ 2) & T1(-3 ^ 2 + 1) & T1(2 ^ 3 * 2) & T1(2 ^ --1) & T1(100 / 2 ^ 2)
    W "plus " & T1(2 ^ +3) & T1(2 ^ +3 ^ 2) & T1(2 ^ Not 0)
    W "e " & T1(Exp(b)) & T1(Exp(i)) & T1(Exp(s)) & T1(Exp(c)) & T1(Exp(z)) & T1(Exp(o)) & T1(Log(b)) & T1(Log(s)) & T1(Log(c)) & T1(Log(z))
    g = 7: g = 2 ^ 40: W "to a Long " & g & E()
    g = 7: g = 2 ^ 0.5 * 10: W "to a Long " & g & E()
    i = 7: i = Log(o): W "Log(True) " & i & E()
    i = 7: i = Exp("x"): W "Exp(x) " & i & E()
    i = 7: i = "x" ^ 2: W "x ^ 2 " & i & E()
    s = 7: s = 10 ^ 39: W "to a Single " & T(CStr(s)) & E()
End Sub

Private Function T1(ByVal D As Double) As String
    T1 = T(CStr(D)) & " "
End Function

Sub Main(): Console.Show
    Dim i As Long, x As Double, y As Double, j As Long
    #If UBE Then
    #Else
    Open App.Path & "\results.txt" For Output As #1
    #End If
    Kinds
    ' the rules and the limits
    For i = -3 To 3
        For j = -3 To 3
            P i, j
            P i / 2, j / 2
        Next
    Next
    P 0, 0.5: P 0, -0.5: P -1, 1E+300: P -1, 1E+15: P -1, 1000000000000001#: P 1, 1E+300: P 1E+300, 0
    P 2, 1023: P 2, 1024: P 2, -1022: P 2, -1074: P 2, -1075: P 2, -1076: P 2, 1023.9999999999999: P -2, -1075: P -2, -1077
    P 10, 308: P 10, 309: P 10, -307: P 10, -323: P 10, -324: P 10, 22: P 10, 23: P 10, 400: P 10, -400: P -10, 309: P -10, -401
    P 2, 1E+300: P 0.5, 1E+300: P 2, -1E+300: P 0.5, -1E+300: P 1.0000000000000002, 1E+18: P 1.0000000000000002, 1E+20
    P 0.9999999999999999, 1E+18: P 0.9999999999999999, 1E+20: P 0.9999999999999999, -1E+20: P 1.7976931348623157E+308, 1
    P 1.7976931348623157E+308, 1.0000000000000002: P 1.7976931348623157E+308, -1: P 5E-324, 1: P 5E-324, 0.5: P 5E-324, -1: P 5E-324, 2
    P 1.1, 10: P 2, 0.5: P 10, -5: P 3, 1 / 3: P 1.0001, 10000: P 10, 15: P 7, 2.5: P 0.5, 0.5: P 1.05, 30: P 1.00416666666667, 360
    L 0: L 1: L -1: L 2: L 10: L 0.5: L 709.78: L 709.782712893384: L 709.782712893385: L 709.79: L 710: L -708.5: L -744: L -744.44
    L -744.5: L -745: L -745.13: L -745.14: L -746: L 1E+300: L -1E+300: L 1E-300: L 5E-324: L 1.7976931348623157E+308: L 1.0000000000000002
    L 0.9999999999999999: L 1E-17: L -1E-17: L 1.1E-16: L 1.2E-16: L -5.5E-17: L -5.6E-17: L 2.718281828459045: L 1E+17
    ' random numbers: of every size, near 1 with large powers, and whole powers
    Seed = 4711
    For i = 1 To 300
        L Abs(RD(-1000, 1000, False)): L RD(-30, 10, False)
        P Abs(RD(-40, 40, False)), RD(-6, 5, False)
        P Abs(RD(-3, 3, False)), RD(-3, 8, False)
        P 1 + RD(-40, -5, False), RD(4, 30, False)
        P RD(-10, 10, False), (Rn() Mod 81) - 40
        P Rn() Mod 200, (Rn() Mod 61) / 4 - 5
    Next
    #If UBE Then
    #Else
    Close #1
    #End If
End Sub
