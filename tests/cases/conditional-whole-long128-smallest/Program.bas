Attribute VB_Name = "Program"
Option Explicit
#Const M = -170141183460469231731687303715884105728
#Const P = -(170141183460469231731687303715884105728)
Sub Main()
  Console.Show
#If CStr(M) = "-170141183460469231731687303715884105728" And CStr(P) = CStr(M) Then
  Console.WriteLine "M and P are the smallest Long128"
#End If
#If CStr(M + 1) = "-170141183460469231731687303715884105727" Then
  Console.WriteLine "M + 1 is exact"
#End If
#If CStr(M - 1) = "-1.70141183460469E+38" Then
  Console.WriteLine "M - 1 is a Double"
#End If
#If 2 ^ -170141183460469231731687303715884105728 = 0 And CStr(-170141183460469231731687303715884105728 * 1) = CStr(M) Then
  Console.WriteLine "after ^ and before * too"
#End If
End Sub
