Attribute VB_Name = "Program"
Option Explicit
#Const B1 = True
#Const I1 = 1
#Const S1 = "abc"
#Const Q1 = (1 = 1)
Sub Main()
  Console.Show
#If Win32 = 1 Then
  Console.WriteLine "w32e1 T"
#Else
  Console.WriteLine "w32e1 F"
#End If
#If Win32 = True Then
  Console.WriteLine "w32et T"
#Else
  Console.WriteLine "w32et F"
#End If
#If Win32 & "" = "1" Then
  Console.WriteLine "w32s1 T"
#Else
  Console.WriteLine "w32s1 F"
#End If
#If Win32 & "" = "True" Then
  Console.WriteLine "w32st T"
#Else
  Console.WriteLine "w32st F"
#End If
#If Win32 & "" = "-1" Then
  Console.WriteLine "w32sm T"
#Else
  Console.WriteLine "w32sm F"
#End If
#If Win16 & "" = "0" Then
  Console.WriteLine "w16s0 T"
#Else
  Console.WriteLine "w16s0 F"
#End If
#If Win16 & "" = "False" Then
  Console.WriteLine "w16sf T"
#Else
  Console.WriteLine "w16sf F"
#End If
#If Win64 & "" = "0" Then
  Console.WriteLine "w64s0 T"
#Else
  Console.WriteLine "w64s0 F"
#End If
#If B1 & "" = "True" Then
  Console.WriteLine "b1s T"
#Else
  Console.WriteLine "b1s F"
#End If
#If B1 & "" = "-1" Then
  Console.WriteLine "b1sm T"
#Else
  Console.WriteLine "b1sm F"
#End If
#If Q1 & "" = "True" Then
  Console.WriteLine "q1s T"
#Else
  Console.WriteLine "q1s F"
#End If
#If Q1 & "" = "-1" Then
  Console.WriteLine "q1sm T"
#Else
  Console.WriteLine "q1sm F"
#End If
#If (1 = 1) & "" = "True" Then
  Console.WriteLine "cmp1 T"
#Else
  Console.WriteLine "cmp1 F"
#End If
#If (Not B1) & "" = "False" Then
  Console.WriteLine "nb T"
#Else
  Console.WriteLine "nb F"
#End If
#If (B1 + 0) & "" = "-1" Then
  Console.WriteLine "ib T"
#Else
  Console.WriteLine "ib F"
#End If
#If Not Win32 Then
  Console.WriteLine "w32n T"
#Else
  Console.WriteLine "w32n F"
#End If
#If Win32 And 2 Then
  Console.WriteLine "w32a T"
#Else
  Console.WriteLine "w32a F"
#End If
#If Undef + 32767 = 32767 Then
  Console.WriteLine "undplus T"
#Else
  Console.WriteLine "undplus F"
#End If
#If UBE & "" = "0" Then
  Console.WriteLine "ub T"
#Else
  Console.WriteLine "ub F"
#End If
#If Undef & "" = "" Then
  Console.WriteLine "uE T"
#Else
  Console.WriteLine "uE F"
#End If
End Sub
