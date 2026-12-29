Option Explicit
Private Type Pair
  A As Long
End Type

Sub Main()
  Dim P(1) As Pair
  Console.WriteLine CStr(IsArray(P))
End Sub
