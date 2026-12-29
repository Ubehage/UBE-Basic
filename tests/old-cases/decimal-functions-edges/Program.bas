'Round of a Decimal to -2 to 31 places, halves of both signs, Int and Fix of Null, Int beyond a Long, ^ of two
'Decimals, \ and Mod with every kind of operand and their errors, and Format with 34 places (0.0.273).
Option Explicit

'Returns text as a Decimal.
Function D(ByVal T As String) As Variant
  D = CDec(T)
End Function

'Returns a Decimal's scale (" s2"), "" for another type.
Function Scl(V As Variant) As String
  If (VarType(V) <> 14) Then Exit Function
  Scl = " s" & PeekByte(VarPtr(V) + 2)
End Function

'Writes a value with its VarType (and its scale when it is a Decimal).
Sub Show(ByVal Label As String, V As Variant)
  Console.WriteLine Label & " " & VarType(V) & " " & CStr(V) & Scl(V)
End Sub

'Writes Round of A to N places, or its error.
Sub R(ByVal Label As String, A As Variant, ByVal N As Long)
  Dim V As Variant
  On Error Resume Next
  V = Round(A, N)
  If (Err.Number <> 0) Then
    Console.WriteLine Label & " round " & N & " err " & Err.Number
  Else
    Show Label & " round " & N, V
  End If
End Sub

'Writes a value formatted with 34 decimal places.
Sub F(ByVal Label As String, V As Variant)
  On Error Resume Next
  Console.WriteLine Label & " " & Format(V, "0.0000000000000000000000000000000000")
  If (Err.Number <> 0) Then Console.WriteLine Label & " err " & Err.Number
End Sub

'Runs every check.
Sub Main()
  Dim N As Long
  Dim X As Variant
  Dim NullValue As Variant

  Console.Show
  For N = -2 To 31
    R "frac", D("0.1234567890123456789012345678"), N
  Next N
  R "max", D("79228162514264337593543950335"), 29
  R "neg", D("-1.5"), 0
  R "neg2", D("-0.4"), 0
  R "neg3", D("-0.04"), 1
  R "neg4", D("-2.5"), 0
  R "neg5", D("-3.5"), 0
  R "pos", D("0.05"), 1
  R "pos2", D("0.15"), 1
  NullValue = Null
  On Error Resume Next
  X = Round(NullValue, 2)
  Console.WriteLine "round null " & VarType(X) & " err " & Err.Number
  Err.Clear
  X = Fix(NullValue)
  Console.WriteLine "fix null " & VarType(X) & " err " & Err.Number
  Err.Clear
  X = Int(D("-0.0000000000000000000000000001"))
  Show "int -tiny", X
  X = Int(D("-79228162514264337593543950334.5"))
  Show "int -max+", X
  Err.Clear
  X = Int(D("-7922816251426433759354395033.5"))
  Show "int -m1", X
  X = D("2") ^ D("0.5")
  Show "2^dec", X
  X = D("-8") ^ D("0.5")
  Console.WriteLine "-8^.5 err " & Err.Number
  Err.Clear
  X = D("10") ^ D("400")
  Console.WriteLine "10^400 err " & Err.Number & " " & VarType(X)
  Err.Clear
  X = D("0") ^ D("-1")
  Console.WriteLine "0^-1 err " & Err.Number
  Err.Clear
  X = D("2.5") \ 0
  Console.WriteLine "2.5\0 err " & Err.Number
  Err.Clear
  X = D("2.5") Mod D("0.4")
  Console.WriteLine "2.5 mod 0.4 err " & Err.Number
  Err.Clear
  X = D("2.5") \ NullValue
  Console.WriteLine "2.5\null " & VarType(X) & " err " & Err.Number
  Err.Clear
  X = D("2.5") \ "abc"
  Console.WriteLine "2.5\abc err " & Err.Number
  Err.Clear
  X = D("7.5") \ CCur(2.5)
  Show "7.5\cur2.5", X
  X = D("7.5") Mod 2.5
  Show "7.5 mod dbl2.5", X
  X = CByte(7) \ D("2")
  Show "byte\dec", X
  X = CInt(7) Mod D("2")
  Show "int mod dec", X
  X = Abs(D("-0.5")) + 0
  Show "abs+0", X
  X = Sgn(D("-0.0000000000000000000000000001"))
  Show "sgn -tiny", X
  F "f tiny", D("0.0000000000000000000000000001")
  F "f frac", D("0.1234567890123456789012345678")
  F "f max", D("79228162514264337593543950335")
End Sub
