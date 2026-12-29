Attribute VB_Name = "SmallPowers"
Option Explicit
' The powers that the compiler makes in place (2 ^ n, 256 ^ n, x ^ 2) against the same powers worked out by std-lib. Expected: 9611 good, 0 wrong.
Option Console
Dim g As Long, b As Long
Sub Check(ByVal n As Double, ByVal x As Double, ByVal y As Double)
    If x = y Then g = g + 1 Else b = b + 1: Console.WriteLine "WRONG " & n & ": " & x & " " & y
End Sub
Sub Main()
    Dim n As Long, two As Double, x As Double, y As Double, e1 As Long, e2 As Long, i As Integer, z As Double
    Console.Show
    For n = -1200 To 1200
        two = 2
        On Error Resume Next
        x = 0: y = 0
        Err.Clear: x = 2 ^ n: e1 = Err.Number
        Err.Clear: y = two ^ CDbl(n): e2 = Err.Number
        Check n, x, y: Check n, e1, e2
        two = 256: x = 0: y = 0
        Err.Clear: x = 256 ^ n: e1 = Err.Number
        Err.Clear: y = two ^ CDbl(n): e2 = Err.Number
        Check n, x, y: Check n, e1, e2
    Next
    i = 3: Check 1, 2 ^ i + 4 ^ i + 8 ^ i + 16 ^ i + 64 ^ i, 8 + 64 + 512 + 4096 + 262144
    x = -3.5: Check 2, x ^ 2, 12.25: Check 3, i ^ 2, 9: Check 4, -2 ^ 2, -4
    x = 1E+200: Err.Clear: x = x ^ 2: Check 5, Err.Number, 6
    Err.Clear: x = 2 ^ 9223372036854775807^: Check 6, Err.Number, 6
    Err.Clear: x = 2 ^ -9223372036854775807^: Check 7, Err.Number + x, 0
    Console.WriteLine g & " good, " & b & " wrong"
End Sub
