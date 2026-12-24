Attribute VB_Name = "Program"
Option Explicit
Sub Show(ByVal Title As String, V As Variant)
  Console.WriteLine Title & ": " & CStr(V) & " " & TypeName(V) & " " & Err.Number
  Err.Clear
End Sub
Sub Main()
  Dim V As Variant
  Console.Show
  On Error Resume Next
  V = Empty: V = -170141183460469231731687303715884105728: Show "-N", V
  V = Empty: V = + - 170141183460469231731687303715884105728: Show "+ -N", V
  V = Empty: V = - + 170141183460469231731687303715884105728: Show "- +N", V
  V = Empty: V = - - - 170141183460469231731687303715884105728: Show "- - -N", V
  V = Empty: V = -(-(-170141183460469231731687303715884105728)): Show "-(-(-N))", V
  V = Empty: V = - - - -170141183460469231731687303715884105728: Show "- - - -N", V
  V = Empty: V = - - (-170141183460469231731687303715884105728 + 1): Show "- - (-N + 1)", V
End Sub
