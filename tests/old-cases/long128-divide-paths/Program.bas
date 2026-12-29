'Long128 \ and Mod on every path of the division: both fit 64 bits, a dividend smaller than the divisor, a divisor
'below 2^32 (four 32-bit limbs), a larger divisor (long division from the dividend's highest bit), with every sign.
Option Explicit

'Writes A \ B and A Mod B.
Sub Show(ByVal A As Long128, ByVal B As Long128)
  Console.WriteLine CStr(A) & " \ " & CStr(B) & " = " & CStr(A \ B) & ", Mod " & CStr(A Mod B)
End Sub

'Returns the next of a sequence of numbers from 0 to 2^31 - 1.
Function NextPiece(ByRef Seed As LongLong) As LongLong
  Seed = (((Seed * 1103515245) + 12345) And 2147483647)
  NextPiece = Seed
End Function

'Returns a number of 31, 62, 93 or 124 bits from the sequence, with a sign from it.
Function MakeNumber(ByRef Seed As LongLong) As Long128
  Dim Number As Long128
  Dim Pieces As Long
  Dim Index As Long

  Pieces = CLng(NextPiece(Seed) And 3)
  Number = NextPiece(Seed)
  For Index = 1 To Pieces
    Number = ((Number * 2147483648) + NextPiece(Seed))
  Next Index
  If ((NextPiece(Seed) And 1) = 1) Then Number = -Number
  MakeNumber = Number
End Function

'Checks A \ B and A Mod B for many pairs: Q * B + R = A, R smaller than B, R with the sign of A or 0.
Sub CheckMany()
  Dim Seed As LongLong
  Dim A As Long128
  Dim B As Long128
  Dim Q As Long128
  Dim R As Long128
  Dim SizeR As Long128
  Dim SizeB As Long128
  Dim Count As Long
  Dim Wrong As Long

  Seed = 20261219
  Do While (Count < 32000)
    A = MakeNumber(Seed)
    B = MakeNumber(Seed)
    If ((Count Mod 4) = 0) Then B = (NextPiece(Seed) * 2) + 1
    If (B <> 0) Then
      Q = (A \ B)
      R = (A Mod B)
      If (R < 0) Then SizeR = -R Else SizeR = R
      If (B < 0) Then SizeB = -B Else SizeB = B
      If (((Q * B) + R) <> A) Then
        Wrong = (Wrong + 1)
      ElseIf (SizeR >= SizeB) Then
        Wrong = (Wrong + 1)
      ElseIf ((R <> 0) And ((R < 0) <> (A < 0))) Then
        Wrong = (Wrong + 1)
      End If
      Count = (Count + 1)
    End If
  Loop
  Console.WriteLine "checked " & CStr(Count) & ", wrong " & CStr(Wrong)
End Sub

Sub Main()
  Dim A As Long128
  Dim B As Long128

  Console.Show
  A = 170141183460469231731687303715884105727
  B = 7
  Show A, B
  A = 170141183460469231731687303715884105727
  B = 10
  Show A, B
  A = 170141183460469231731687303715884105727
  B = 4294967295
  Show A, B
  A = 170141183460469231731687303715884105727
  B = 4294967296
  Show A, B
  A = 170141183460469231731687303715884105727
  B = 1
  Show A, B
  A = -170141183460469231731687303715884105727 - 1
  B = 10
  Show A, B
  A = -170141183460469231731687303715884105727 - 1
  B = -10
  Show A, B
  A = -170141183460469231731687303715884105727 - 1
  B = 3
  Show A, B
  A = -170141183460469231731687303715884105727 - 1
  B = 4294967295
  Show A, B
  A = -170141183460469231731687303715884105727 - 1
  B = 4294967296
  Show A, B
  A = -170141183460469231731687303715884105727 - 1
  B = -170141183460469231731687303715884105727 - 1
  Show A, B
  A = -170141183460469231731687303715884105727 - 1
  B = 170141183460469231731687303715884105727
  Show A, B
  A = 170141183460469231731687303715884105727
  B = -170141183460469231731687303715884105727 - 1
  Show A, B
  A = 170141183460469231731687303715884105727
  B = 170141183460469231731687303715884105727
  Show A, B
  A = 170141183460469231731687303715884105727
  B = -170141183460469231731687303715884105727
  Show A, B
  A = 79228162514264337593543950335
  B = 1000000000
  Show A, B
  A = -79228162514264337593543950335
  B = 1000000000
  Show A, B
  A = 79228162514264337593543950335
  B = -100000000
  Show A, B
  A = 79228162514264337593543950335
  B = 18446744073709551616
  Show A, B
  A = 79228162514264337593543950335
  B = 18446744073709551617
  Show A, B
  A = 79228162514264337593543950335
  B = 79228162514264337593543950335
  Show A, B
  A = 79228162514264337593543950334
  B = 79228162514264337593543950335
  Show A, B
  A = -79228162514264337593543950334
  B = 79228162514264337593543950335
  Show A, B
  A = 5
  B = 79228162514264337593543950335
  Show A, B
  A = -5
  B = 18446744073709551616
  Show A, B
  A = 18446744073709551616
  B = 18446744073709551617
  Show A, B
  A = 18446744073709551617
  B = 18446744073709551616
  Show A, B
  A = 340282366920938463463374607431768211
  B = 4294967291
  Show A, B
  A = 340282366920938463463374607431768211
  B = -4294967291
  Show A, B
  A = -340282366920938463463374607431768211
  B = -2
  Show A, B
  A = 340282366920938463463374607431768211
  B = 12345678901234567890123
  Show A, B
  A = 9223372036854775808
  B = 3
  Show A, B
  A = -9223372036854775809
  B = 3
  Show A, B
  A = 99999999999999999999999999999999999999
  B = 100000000000000000000000000000000000000
  Show A, B
  A = 100000000000000000000000000000000000000
  B = 99999999999999999999999999999999999999
  Show A, B
  CheckMany
End Sub
