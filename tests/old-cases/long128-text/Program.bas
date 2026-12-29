Function Main() As Long
  Dim A As Long128
  Dim S As String
  Dim R As Long

  A = 170141183460469231731687303715884105727
  If (CStr(A) = "170141183460469231731687303715884105727") Then R = (R + 1)
  A = -170141183460469231731687303715884105727 - 1
  If (("x" & A) = "x-170141183460469231731687303715884105728") Then R = (R + 2)
  S = A
  If (S = "-170141183460469231731687303715884105728") Then R = (R + 4)
  A = 1000000000000000000000000000000000001
  If ((A & "") = "1000000000000000000000000000000000001") Then R = (R + 8)
  A = -9223372036854775808
  If (CStr(A) = "-9223372036854775808") Then R = (R + 16)
  A = -5
  If (CStr(A) = "-5") Then R = (R + 32)
  A = 0
  If (CStr(A) = "0") Then R = (R + 64)
  A = 1000000000000000000
  If (Same(A, "1000000000000000000")) Then R = (R + 128)
  A = -18446744073709551616
  If (Same(A, "-18446744073709551616")) Then R = (R + 256)
  If (Str(A) = "-18446744073709551616") Then R = (R + 512)
  A = 18446744073709551616
  If (Str(A) = " 18446744073709551616") Then R = (R + 1024)
  Main = R
End Function

Function Same(ByVal Text As String, ByVal Expected As String) As Boolean
  Same = (Text = Expected)
End Function
