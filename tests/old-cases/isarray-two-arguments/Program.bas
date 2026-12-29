Option Explicit
Private Type Pair
  A As Long
End Type

Sub Main()
  Dim D() As Long
  Console.WriteLine CStr(IsArray(D, 1))
End Sub
