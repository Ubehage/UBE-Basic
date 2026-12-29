Enum Foo
  Foo = 4
End Enum

Function Main() As Long
  If (Foo = 4) Then Main = Foo.Foo
End Function
