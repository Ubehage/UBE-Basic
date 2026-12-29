Attribute VB_Name = "NumFns"
Option Explicit
' Abs, Sgn, Int, Fix, Round without decimals and Sqr: VB6 and UBE compile this same file, and their outputs
' are compared (vb6-lang/measure/m100-number-functions holds VB6's).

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

Private Sub Dbl(ByVal X As Double)
    Dim r As String, d As Double, f As Single
    On Error Resume Next
    d = Abs(X): r = DB(X) & ": " & DB(d)
    d = Int(X): r = r & " " & DB(d)
    d = Fix(X): r = r & " " & DB(d)
    d = Round(X): r = r & " " & DB(d) & " " & Sgn(X)
    d = 7: d = Sqr(X): r = r & " " & DB(d) & E()
    f = 0: f = X: E
    r = r & " | " & SB(f) & ": " & SB(Abs(f)) & " " & SB(Int(f)) & " " & SB(Fix(f)) & " " & SB(Round(f)) & " " & Sgn(f)
    W r
End Sub

Private Sub Cur(ByVal X As Currency)
    Dim r As String, c As Currency
    On Error Resume Next
    r = T(X) & ": "
    c = 7: c = Abs(X): r = r & T(c) & E()
    c = 7: c = Int(X): r = r & " " & T(c) & E()
    c = 7: c = Fix(X): r = r & " " & T(c) & E()
    c = 7: c = Round(X): r = r & " " & T(c) & E() & " " & Sgn(X)
    W r
End Sub

Private Sub Whole()
    Dim i As Integer, l As Long, y As Byte, b As Boolean, s As String, d As Double, n As Integer
    On Error Resume Next
    i = -5: l = -70000: y = 200: b = True: s = "-7": s = s & T("")
    W "Abs " & Abs(i) & " " & Abs(l) & " " & Abs(y) & " " & Abs(b) & " " & Abs(s) & " " & Abs(-3) & " " & Abs(0)
    W "Int " & Int(i) & " " & Int(l) & " " & Int(y) & " " & Int(b) & " " & Int(s) & " " & Int(7.9)
    W "Fix " & Fix(i) & " " & Fix(l) & " " & Fix(y) & " " & Fix(b) & " " & Fix(s) & " " & Fix(-7.9)
    W "Sgn " & Sgn(i) & " " & Sgn(l) & " " & Sgn(y) & " " & Sgn(b) & " " & Sgn(s) & " " & Sgn(0) & " " & Sgn(CByte(0)) & " " & Sgn(70000)
    W "Round " & Round(i) & " " & Round(l) & " " & Round(y) & " " & Round(b) & " " & Round(s) & " " & Round(i, 2) & " " & Round(l, 30)
    W "Sqr " & Sqr(y + 25) & " " & Sqr("16") & " " & Sqr(9) & " " & T(Sqr(6.25@)) & " " & Sqr(False)
    i = -32768: n = 7: n = Abs(i): W "Abs i " & n & E()
    l = -2147483647 - 1: l = Abs(l): W "Abs l " & l & E()
    i = 7: i = Int(-32768.1): W "Int i " & i & E()
    i = 7: i = Fix(-32768.9): W "Fix i " & i & E()
    d = 7: d = Abs("x"): W "Abs x " & d & E()
    d = 7: d = Round(1.5, -1): W "Round -1 " & d & E()
    d = 7: d = Round(1.5, 23): W "Round 23 " & d & E()
    i = 7: i = Round(i, -1): W "Round i -1 " & i & E()
    d = 7: d = Sqr(-1): W "Sqr -1 " & d & E()
    d = 7: d = Sqr(-1E-300): W "Sqr -1E-300 " & d & E()
End Sub

Sub Main(): Console.Show
    Dim i As Long
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Seed = 815
    Whole
    Dbl 0: Dbl 0.5: Dbl 1.5: Dbl 2.5: Dbl -0.5: Dbl -1.5: Dbl -2.5: Dbl 0.49999999999999994: Dbl -0.49999999999999994: Dbl 1E-300: Dbl -1E-300
    Dbl 4503599627370495.5: Dbl 4503599627370496#: Dbl -4503599627370495.5: Dbl 9007199254740993#: Dbl 1E+300: Dbl -1E+300: Dbl 8388607.5: Dbl 8388608.5
    Dbl 2: Dbl 3: Dbl 10: Dbl 0.1: Dbl -0.9999999999999999: Dbl 0.9999999999999999: Dbl 1E+18: Dbl -1E+19
    Cur 0.5@: Cur 1.5@: Cur 2.5@: Cur -0.5@: Cur -1.5@: Cur -2.5@: Cur -0.0001@: Cur 0.9999@: Cur 922337203685477.5807@: Cur -922337203685477.5807@
    Cur -922337203685477.5807@ - 0.0001@: Cur 0@: Cur -7@: Cur 922337203685477.4999@
    For i = 1 To 400: Dbl RD(-6, 60, (i And 1) = 0): Next
    For i = 1 To 100: Dbl RD(-300, 300, False): Next
    W "done"
#If UBE Then
#Else
    Close #1
#End If
End Sub
