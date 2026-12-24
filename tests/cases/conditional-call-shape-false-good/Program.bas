Option Explicit
Sub Main()
  Console.Show
#If 0 Then
#If Foo() Then
#Else
  Console.WriteLine "wrong: Foo()"
#End If
#End If
#If 0 Then
#If Foo(1, 2) Then
#Else
  Console.WriteLine "wrong: Foo(1, 2)"
#End If
#End If
#If 0 Then
#If Foo(, 1) Then
#Else
  Console.WriteLine "wrong: Foo(, 1)"
#End If
#End If
#If 0 Then
#If Foo(1, , 2) Then
#Else
  Console.WriteLine "wrong: Foo(1, , 2)"
#End If
#End If
#If 0 Then
#If Foo(1)(2) Then
#Else
  Console.WriteLine "wrong: Foo(1)(2)"
#End If
#End If
#If 0 Then
#If Foo()() Then
#Else
  Console.WriteLine "wrong: Foo()()"
#End If
#End If
#If 0 Then
#If Foo(1)(, 2) Then
#Else
  Console.WriteLine "wrong: Foo(1)(, 2)"
#End If
#End If
#If 0 Then
#If Foo (1) Then
#Else
  Console.WriteLine "wrong: Foo (1)"
#End If
#End If
#If 0 Then
#If -Foo(1) Then
#Else
  Console.WriteLine "wrong: -Foo(1)"
#End If
#End If
#If 0 Then
#If Foo(1) ^ 2 Then
#Else
  Console.WriteLine "wrong: Foo(1) ^ 2"
#End If
#End If
#If 0 Then
#If Foo(A:=1) Then
#Else
  Console.WriteLine "wrong: Foo(A:=1)"
#End If
#End If
#If 0 Then
#If Foo(1, B:=2) Then
#Else
  Console.WriteLine "wrong: Foo(1, B:=2)"
#End If
#End If
#If 0 Then
#If Foo.Bar(1) Then
#Else
  Console.WriteLine "wrong: Foo.Bar(1)"
#End If
#End If
#If 0 Then
#If Foo.Bar Then
#Else
  Console.WriteLine "wrong: Foo.Bar"
#End If
#End If
#If 0 Then
#If A.B.C Then
#Else
  Console.WriteLine "wrong: A.B.C"
#End If
#End If
#If 0 Then
#If Foo(1).Bar Then
#Else
  Console.WriteLine "wrong: Foo(1).Bar"
#End If
#End If
#If 0 Then
#If Not Foo(Not 1) Then
#Else
  Console.WriteLine "wrong: Not Foo(Not 1)"
#End If
#End If
  Console.WriteLine "end"
End Sub
