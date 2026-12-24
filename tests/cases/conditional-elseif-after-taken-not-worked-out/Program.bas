Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If 1 Then
  Console.WriteLine "first"
#ElseIf 1 / 0 Then
  Console.WriteLine "second"
#ElseIf "a" * 2 Then
#ElseIf Foo(1, 2) Then
#ElseIf Nothing Then
#ElseIf Null Then
#ElseIf CByte(300) Then
#ElseIf CVErr(1) + 1 Then
#ElseIf 1E999 Then
#ElseIf 99999999999999999999999@ Then
#ElseIf 99999999999999999999999999999999999999999999999 Then
#ElseIf #99/99/9999# Then
#Else
  Console.WriteLine "else"
#End If
#If 0 Then
#ElseIf 2 Then
  Console.WriteLine "taken elseif"
#ElseIf 1 \ 0 Then
#ElseIf Bar(3) Then
#End If
#If 1 Then
  Console.WriteLine "first again"
#ElseIf 1E999 Then
#End If
  Console.WriteLine "done"
End Sub
