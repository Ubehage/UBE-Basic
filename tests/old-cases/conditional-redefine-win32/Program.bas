Attribute VB_Name = "Program"
Option Explicit
#Const Win32 = 0
Sub Main()
  Console.Show
#If Win32 Then
  Console.WriteLine "Win32 still"
#Else
  Console.WriteLine "Win32 now 0"
#End If
End Sub
