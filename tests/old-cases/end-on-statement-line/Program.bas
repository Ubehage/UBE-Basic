Option Explicit
Sub Main()
  Console.Show
  A
  Console.WriteLine B()
  C 3
  D
End Sub
Sub A(): Console.WriteLine "a": End Sub
Function B() As Long: B = 5: End Function
Sub C(ByVal N As Long)
  If N > 2 Then Console.WriteLine "big" Else Console.WriteLine "small"
  Console.WriteLine N: End Sub
Sub D(): Foo: Foo: End Sub
Sub Foo()
  Console.WriteLine "foo"
End Sub
