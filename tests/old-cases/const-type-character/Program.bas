Option Explicit
Const A& = 5
Const I% = 32767, S! = 0.1, D# = 0.1
Public Const T$ = "abc"
Private Const L& = 2.5, Z% = 3.5
Const K& = 2147483647, B! = 1 / 3, E# = 1 / 3
Const X% = 7, Y& = X * 2, W$ = T & "d"
Const Big% = (1 + 2), _
  Last$ = "z"
Sub Main()
  Console.Show
  Console.WriteLine A & " " & I & " " & S & " " & D & " " & T & " " & L & " " & Z
  Console.WriteLine CDbl(S) & " " & CDbl(B) & " " & E
  Console.WriteLine K & " " & Y & " " & W
  Console.WriteLine (S * 3) & " " & (D * 3)
  Console.WriteLine Big & " " & Last
End Sub
