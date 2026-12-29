Option Explicit
#Const C = 30
Sub Main()
  Console.Show
  Console.WriteLine "A " & AValue()
  Console.WriteLine "B " & BValue()
  Console.WriteLine "C " & CValue()
  Other.Show
End Sub

Private Function AValue() As String
#If A = 1 Then
  AValue = "1 (project)"
#ElseIf A = 7 Then
  AValue = "7 (command line)"
#Else
  AValue = "other"
#End If
End Function

Private Function BValue() As String
#If B = 2 Then
  BValue = "2 (project)"
#Else
  BValue = "other"
#End If
End Function

Private Function CValue() As String
#If C = 30 Then
  CValue = "30 (module)"
#ElseIf C = 3 Then
  CValue = "3 (project)"
#Else
  CValue = "other"
#End If
End Function
