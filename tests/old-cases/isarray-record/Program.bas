Option Explicit
Private Type Pair
  A As Long
End Type

Sub Main()
  Dim One As Pair
  Console.WriteLine CStr(IsArray(One))
End Sub
