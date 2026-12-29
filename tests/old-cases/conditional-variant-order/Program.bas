Attribute VB_Name = "Program"
Option Explicit
#Const B = False
#Const T = True
#Const S = "abc"
#Const N = 5
Sub Main()
  Console.Show
#If T = "-1" Then
  Console.WriteLine "tm1 T"
#Else
  Console.WriteLine "tm1 F"
#End If
#If T < "a" Then
  Console.WriteLine "tlt T"
#Else
  Console.WriteLine "tlt F"
#End If
#If T > "a" Then
  Console.WriteLine "tgt T"
#Else
  Console.WriteLine "tgt F"
#End If
#If B < "a" Then
  Console.WriteLine "blt T"
#Else
  Console.WriteLine "blt F"
#End If
#If B > "a" Then
  Console.WriteLine "bgt T"
#Else
  Console.WriteLine "bgt F"
#End If
#If B = "" Then
  Console.WriteLine "bem T"
#Else
  Console.WriteLine "bem F"
#End If
#If T = "true" Then
  Console.WriteLine "tTrue T"
#Else
  Console.WriteLine "tTrue F"
#End If
#If "True" = T Then
  Console.WriteLine "tt2 T"
#Else
  Console.WriteLine "tt2 F"
#End If
#If S = T Then
  Console.WriteLine "st T"
#Else
  Console.WriteLine "st F"
#End If
#If S > N Then
  Console.WriteLine "sn T"
#Else
  Console.WriteLine "sn F"
#End If
#If S < N Then
  Console.WriteLine "sn2 T"
#Else
  Console.WriteLine "sn2 F"
#End If
#If N = "5" Then
  Console.WriteLine "ns T"
#Else
  Console.WriteLine "ns F"
#End If
#If "5" = N Then
  Console.WriteLine "sn5 T"
#Else
  Console.WriteLine "sn5 F"
#End If
#If S & N = "abc5" Then
  Console.WriteLine "s5 T"
#Else
  Console.WriteLine "s5 F"
#End If
#If T + 1 = 0 Then
  Console.WriteLine "bp T"
#Else
  Console.WriteLine "bp F"
#End If
#If T & "" = "True" Then
  Console.WriteLine "bcat T"
#Else
  Console.WriteLine "bcat F"
#End If
End Sub
