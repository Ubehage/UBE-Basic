Attribute VB_Name = "Program"
Option Explicit
#Const A = 99999999999999999999
#Const M = -9223372036854775808
#Const L = 9223372036854775807
#Const B = 170141183460469231731687303715884105727
Sub Main()
  Console.Show
#If A + 1 = 100000000000000000000 Then
  Console.WriteLine "A + 1 is exact"
#End If
#If A = 99999999999999999998 Then
  Console.WriteLine "A is rounded"
#Else
  Console.WriteLine "A is exact"
#End If
#If M = -9223372036854775807 Then
  Console.WriteLine "M is rounded"
#ElseIf M = -9223372036854775807 - 1 Then
  Console.WriteLine "M is the smallest LongLong"
#End If
#If CStr(A * 10) = "999999999999999999990" Then
  Console.WriteLine "A * 10 is exact"
#End If
#If A \ 3 = 33333333333333333333 And A Mod 7 = 99999999999999999999 - 7 * 14285714285714285714 Then
  Console.WriteLine "A \ 3 and A Mod 7 are exact"
#End If
#If -A = -99999999999999999999 And Abs(-A) = A And Sgn(-A) = -1 And Fix(A) = A Then
  Console.WriteLine "-A, Abs, Sgn and Fix are exact"
#End If
#If 170141183460469231731687303715884105727 > 170141183460469231731687303715884105726 Then
  Console.WriteLine "the largest Long128 is exact"
#End If
#If CStr(B + 1) = "1.70141183460469E+38" Then
  Console.WriteLine "B + 1 is a Double"
#End If
#If CStr(L + 1) = "9.22337203685478E+18" Then
  Console.WriteLine "L + 1 is a Double"
#End If
#If CStr(A Or 1) = "99999999999999999999" And CStr(Not A) = "-100000000000000000000" Then
  Console.WriteLine "Or and Not are exact"
#End If
#If A + 0.5 = 1E+20 Then
  Console.WriteLine "A + 0.5 is a Double"
#End If
#If A > 1@ And -A < 1@ Then
  Console.WriteLine "A compares with a Currency"
#End If
End Sub
