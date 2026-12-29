Option Explicit
Sub Main()
  Console.Show
  Console.WriteLine UBound(F())
End Sub
Function F() As Variant
  ReDim F(4)
End Function
