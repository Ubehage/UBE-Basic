Attribute VB_Name = "MathThreads"
Option Explicit
' The math functions on 8 threads that all need their tables for the first time at once: each must get what
' one thread alone gets. Also the types their arguments may have and the errors in expressions.
Private Type OneDouble
    V As Double
End Type
Private Type OneLong
    L As LongLong
End Type
Private Ready As Long
Private Sums(0 To 8) As LongLong

Private Function Mix(ByVal H As LongLong, ByVal D As Double) As LongLong
    Dim x As OneDouble, y As OneLong
    x.V = D
    LSet y = x
    Mix = ((H And 1152921504606846975^) * 7 Xor y.L) And 9223372036854775807^
End Function

Private Sub Work(ByVal Slot As Long)
    Dim i As Long, h As LongLong, x As Double, n As Long
    ' all at once
    If Slot > 0 Then
        n = AtomicAdd(Ready, 1)
        Do While AtomicAdd(Ready, 0) < 8
        Loop
    End If
    For i = 1 To 2000
        x = i * 0.37
        h = Mix(h, Sin(x)): h = Mix(h, Cos(x)): h = Mix(h, Tan(x)): h = Mix(h, Atn(x))
        h = Mix(h, Exp(x / 2)): h = Mix(h, Log(x)): h = Mix(h, x ^ 1.7)
        On Error Resume Next
        x = Log(-x)
        If Err.Number <> 5 Then h = 1
        x = 10 ^ (300 + i)
        If i > 8 And Err.Number <> 6 And Err.Number <> 5 Then h = 2
        On Error GoTo 0
    Next
    Sums(Slot) = h
End Sub

Sub Main(): Console.Show
    Dim t(1 To 8) As Thread, i As Long, bad As Long
    For i = 1 To 8
        Set t(i) = CallNew Work(i)
    Next
    For i = 1 To 8
        t(i).Wait
    Next
    Work 0
    For i = 1 To 8
        If Sums(i) <> Sums(0) Or Sums(i) < 3 Then bad = bad + 1
    Next
    Console.WriteLine "8 threads, " & bad & " wrong, " & Sums(0)
End Sub
