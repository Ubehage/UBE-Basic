Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If Undef + "1" = "01" Then
  Console.WriteLine "u01 T"
#Else
  Console.WriteLine "u01 F"
#End If
#If Undef + "1" = 1 Then
  Console.WriteLine "u1 T"
#Else
  Console.WriteLine "u1 F"
#End If
#If Undef = "00" Then
  Console.WriteLine "u00 T"
#Else
  Console.WriteLine "u00 F"
#End If
#If 0 = "00" Then
  Console.WriteLine "n00 T"
#Else
  Console.WriteLine "n00 F"
#End If
#If Undef + 32767 + 1 = 32768 Then
  Console.WriteLine "ovf T"
#Else
  Console.WriteLine "ovf F"
#End If
#If Win16 + "1" = "01" Then
  Console.WriteLine "w16p T"
#Else
  Console.WriteLine "w16p F"
#End If
#If Win32 + "1" = 2 Then
  Console.WriteLine "w32p T"
#Else
  Console.WriteLine "w32p F"
#End If
#If "1" + 0 = 1 Then
  Console.WriteLine "s1p T"
#Else
  Console.WriteLine "s1p F"
#End If
End Sub
