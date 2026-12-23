Attribute VB_Name = "Program"
Option Explicit
#Const A = 1
Sub Main()
  Console.Show
#If A = _
  1 Then
  Console.WriteLine "cont T"
#End If
#If A = 1 Then ' a comment
  Console.WriteLine "comment T"
#Else ' c2
#End If ' c3
#Const B = 2 ' c4
#If B = 2 Then: Console.WriteLine "colon"
#End If
End Sub
