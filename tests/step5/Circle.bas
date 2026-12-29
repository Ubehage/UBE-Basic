Attribute VB_Name = "CircleTest"
Option Explicit
' Sin, Cos, Tan and Atn: VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m102-circle holds VB6's). Every number is printed as the two halves of its bits.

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

Private Sub S(ByVal X As Double)
    Dim r As Double
    On Error Resume Next
    r = -77: r = Sin(X): W "s " & DB(X) & " " & DB(r) & E()
    r = -77: r = Cos(X): W "c " & DB(X) & " " & DB(r) & E()
    r = -77: r = Tan(X): W "t " & DB(X) & " " & DB(r) & E()
    r = -77: r = Atn(X): W "a " & DB(X) & " " & DB(r) & E()
End Sub

Sub Main(): Console.Show
    Dim i As Long, x As Double, j As Long, c As Currency, b As Byte, z As String
    #If UBE Then
    #Else
    Open App.Path & "\results.txt" For Output As #1
    #End If
    c = 2.5: b = 1: z = "2"
    W "kinds " & T(CStr(Sin(c))) & " " & T(CStr(Cos(b))) & " " & T(CStr(Tan(z))) & " " & T(CStr(Atn(True))) & " " & T(CStr(Atn(1) * 4))
    S 0: S 1: S -1: S 0.5: S 2: S 3.14159: S 100: S 100000: S 10000000000#: S 1E+15: S 1E+18: S 9.223372E+18: S 9.2233719E+18: S -9.223372E+18
    S 1E+300: S -1E+300: S 5E-324: S 1E-300: S -1E-9: S 7.450580596923828E-09: S 0.00001: S 0.785398163397448: S 0.7853981633974483: S 0.7853981633974484
    S 1.5707963267948966: S 1.5707963267948968: S 1.5707963267948963: S 3.141592653589793: S 6.283185307179586: S 6381956970095103# * 2 ^ 10: S 0.015625: S 0.0156249999999999
    S 0.9999999999999999: S 1.0000000000000002: S 63.99999999999999: S 64: S 64.00000000000001: S 65: S 1E+19: S 1.1E+19: S 18014398509481984#: S 40000000000000000#
    Seed = 815
    For i = 0 To 100
        S i / 16
    Next
    For i = 1 To 40
        ' near the multiples of pi / 2
        x = i * 1.5707963267948966
        S x: S -x
    Next
    For i = 1 To 300
        S RD(-3, 4, False)
        S RD(-27, 63, False)
        S RD(-10, 10, True)
    Next
    #If UBE Then
    #Else
    Close #1
    #End If
End Sub
