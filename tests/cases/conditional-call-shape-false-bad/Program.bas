Option Explicit
Sub Main()
  Console.Show
#If 0 Then
#If Foo(1 +) Then
#Else
  Console.WriteLine "no directive: Foo(1 +)"
#End If
#If 0 Then
#If Foo(,) Then
#Else
  Console.WriteLine "no directive: Foo(,)"
#End If
#If 0 Then
#If Foo(1, ) Then
#Else
  Console.WriteLine "no directive: Foo(1, )"
#End If
#If 0 Then
#If Foo(Not) Then
#Else
  Console.WriteLine "no directive: Foo(Not)"
#End If
#If 0 Then
#If Foo(1 To 2) Then
#Else
  Console.WriteLine "no directive: Foo(1 To 2)"
#End If
#If 0 Then
#If CInt(1)(2) Then
#Else
  Console.WriteLine "no directive: CInt(1)(2)"
#End If
#If 0 Then
#If (1)(2) Then
#Else
  Console.WriteLine "no directive: (1)(2)"
#End If
#If 0 Then
#If Len("a")(1) Then
#Else
  Console.WriteLine "no directive: Len(""a"")(1)"
#End If
#If 0 Then
#If Foo(1) Foo Then
#Else
  Console.WriteLine "no directive: Foo(1) Foo"
#End If
  Console.WriteLine "end"
End Sub
