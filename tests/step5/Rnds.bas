Attribute VB_Name = "Rnds"
Option Explicit
' Rnd and Randomize: VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m103-rnd holds VB6's). A number is printed as Rnd * 2^24, its seed.

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function N(ByVal R As Single) As String
    N = CStr(CLng(R * 16777216)) & " "
End Function

Private Function Five() As String
    Five = N(Rnd) & N(Rnd()) & N(Rnd(1)) & N(Rnd(0)) & N(Rnd(7.5))
End Function

Private Sub R(ByVal D As Double)
    Dim s As String
    On Error Resume Next
    s = N(Rnd(-1))
    Randomize D
    W "Randomize " & s & Five() & Err.Number
    Err.Clear
    Randomize D
    s = "again " & Five()
    s = s & N(Rnd(D))
    W s & Err.Number
End Sub

Sub Main(): Console.Show
    Dim i As Long, h As Double, x As Single, c As Currency, v As Double, lo As Single, hi As Single
    #If UBE Then
    #Else
    Open App.Path & "\results.txt" For Output As #1
    #End If
    W "start " & Five()
    For i = 1 To 200000
        x = Rnd
        h = h * 31 + x * 16777216
        h = h - Int(h / 1000000007#) * 1000000007#
    Next
    W "200000: " & h & " " & N(Rnd(0))
    W "negative " & N(Rnd(-1)) & N(Rnd(-1)) & N(Rnd(-2)) & N(Rnd(-0.1)) & N(Rnd(-1E+30)) & N(Rnd(-1E-40)) & N(Rnd) & N(Rnd(-3.14159)) & N(Rnd(1E-45))
    c = -2.5
    W "types " & N(Rnd(c)) & N(Rnd("3")) & N(Rnd(True)) & N(Rnd(False)) & N(Rnd(CByte(0))) & N(Math.Rnd)
    R 0: R 1: R -1: R 0.5: R 1234567: R 1E+300: R -1E-300: R 42.195: R 2147483647: R 65536
    Rnd -7
    Randomize "12"
    W "text " & Five()
    Rnd -7
    Randomize (12)
    W "same " & Five()
    Call Randomize(c)
    W "Currency " & Five()
    Math.Randomize 5
    W "Math " & Five()
    On Error Resume Next
    x = 7: x = Rnd(1E+300): W "too large " & N(x) & Err.Number: Err.Clear
    x = 7: x = Rnd("x"): W "no number " & N(x) & Err.Number: Err.Clear
    Randomize "x": W "no number " & Err.Number & " " & Five(): Err.Clear
    ' without a number: other numbers, always from 0 up to below 1
    Randomize
    lo = 1
    For i = 1 To 100000
        x = Rnd
        v = v + x
        If x < lo Then lo = x
        If x > hi Then hi = x
    Next
    W "timer " & (lo >= 0) & " " & (hi < 1) & " " & (lo < 0.001) & " " & (hi > 0.999) & " " & (Abs(v / 100000 - 0.5) < 0.01) & " " & N(Rnd(-1)) & N(Rnd)
    #If UBE Then
    #Else
    Close #1
    #End If
End Sub
