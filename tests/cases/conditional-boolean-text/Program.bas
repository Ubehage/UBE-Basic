Attribute VB_Name = "Program"
Option Explicit
#Const Z = 0
#Const B = False
#Const T = True
Sub Main()
  Console.Show
#If Z = "0" Then
  Console.WriteLine "z0 T"
#Else
  Console.WriteLine "z0 F"
#End If
#If Z < "1" Then
  Console.WriteLine "zlt T"
#Else
  Console.WriteLine "zlt F"
#End If
#If B = "0" Then
  Console.WriteLine "b0 T"
#Else
  Console.WriteLine "b0 F"
#End If
#If B = "False" Then
  Console.WriteLine "bf T"
#Else
  Console.WriteLine "bf F"
#End If
#If T = "True" Then
  Console.WriteLine "tt T"
#Else
  Console.WriteLine "tt F"
#End If
#If Win32 = "1" Then
  Console.WriteLine "w32 T"
#Else
  Console.WriteLine "w32 F"
#End If
End Sub
