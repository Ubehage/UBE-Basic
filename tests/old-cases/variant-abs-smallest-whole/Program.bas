Attribute VB_Name = "Program"
Option Explicit
#Const M = -170141183460469231731687303715884105728
Sub Main()
  Dim V
  Dim W
  Dim L As Long
  Dim LL As LongLong
  Dim H As Long128
  Console.Show
  On Error Resume Next
  V = -170141183460469231731687303715884105728
  W = Empty
  W = Abs(V)
  Console.WriteLine "Variant Long128: " & CStr(Err.Number) & " " & TypeName(W) & " " & CStr(W) & " " & CStr(W = -V) & " " & CStr(W = 2 ^ 127)
  Err.Clear
  V = CLngLng("-9223372036854775808")
  W = Empty
  W = Abs(V)
  Console.WriteLine "Variant LongLong: " & CStr(Err.Number) & " " & TypeName(W) & " " & CStr(W) & " " & CStr(W = -V) & " " & CStr(W = 2 ^ 63)
  Err.Clear
  V = CLngLng("-9223372036854775807")
  W = Abs(V)
  Console.WriteLine "Variant LongLong + 1: " & CStr(Err.Number) & " " & TypeName(W) & " " & CStr(W)
  V = -170141183460469231731687303715884105727
  W = Abs(V)
  Console.WriteLine "Variant Long128 + 1: " & CStr(Err.Number) & " " & TypeName(W) & " " & CStr(W)
  V = CLng(-2147483647) - 1
  W = Abs(V)
  Console.WriteLine "Variant Long: " & CStr(Err.Number) & " " & TypeName(W) & " " & CStr(W)
  V = CInt(-32767) - 1
  W = Abs(V)
  Console.WriteLine "Variant Integer: " & CStr(Err.Number) & " " & TypeName(W) & " " & CStr(W)
  L = -2147483647 - 1
  L = Abs(L)
  Console.WriteLine "typed Long: " & CStr(Err.Number) & " " & CStr(L)
  Err.Clear
  LL = CLngLng("-9223372036854775808")
  LL = Abs(LL)
  Console.WriteLine "typed LongLong: " & CStr(Err.Number) & " " & CStr(LL)
  Err.Clear
  H = -170141183460469231731687303715884105728
  H = Abs(H)
  Console.WriteLine "typed Long128: " & CStr(Err.Number) & " " & CStr(H)
  Err.Clear
#If CStr(Abs(M)) = "1.70141183460469E+38" And Abs(M) = 2 ^ 127 Then
  Console.WriteLine "#If Abs(M) is the Double"
#Else
  Console.WriteLine "#If Abs(M) differs"
#End If
End Sub
