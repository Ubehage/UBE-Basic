Private Function Foo() As Long
End Function

Sub Main()
  Dim X As Long
  Call Foo(AddressOf Foo)
End Sub
