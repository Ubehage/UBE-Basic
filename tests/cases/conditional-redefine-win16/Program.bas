Attribute VB_Name = "Program"
Option Explicit
#Const Win16 = 1
Sub Main()
  Console.Show
#If Win16 Then
  Console.WriteLine "Win16 now 1"
#End If
End Sub
