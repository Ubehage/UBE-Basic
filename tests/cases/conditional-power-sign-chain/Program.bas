Attribute VB_Name = "Program"
Option Explicit
#Const P = 2 ^ -3 ^ 2
Sub Main()
  Console.Show
  Console.WriteText CStr(2 ^ -1 ^ 2)
#If CStr(2 ^ -1 ^ 2) = "0.5" Then
  Console.WriteLine " same in #If: 2 ^ -1 ^ 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ -1 ^ 2"
#End If
  Console.WriteText CStr(2 ^ -(1) ^ 2)
#If CStr(2 ^ -(1) ^ 2) = "0.5" Then
  Console.WriteLine " same in #If: 2 ^ -(1) ^ 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ -(1) ^ 2"
#End If
  Console.WriteText CStr(2 ^ -3 ^ 2)
#If CStr(2 ^ -3 ^ 2) = "0.001953125" Then
  Console.WriteLine " same in #If: 2 ^ -3 ^ 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ -3 ^ 2"
#End If
  Console.WriteText CStr(2 ^ -2 ^ -1)
#If CStr(2 ^ -2 ^ -1) = "0.707106781186548" Then
  Console.WriteLine " same in #If: 2 ^ -2 ^ -1"
#Else
  Console.WriteLine " differs in #If: 2 ^ -2 ^ -1"
#End If
  Console.WriteText CStr(-2 ^ 2)
#If CStr(-2 ^ 2) = "-4" Then
  Console.WriteLine " same in #If: -2 ^ 2"
#Else
  Console.WriteLine " differs in #If: -2 ^ 2"
#End If
  Console.WriteText CStr(2 ^ - - 2)
#If CStr(2 ^ - - 2) = "4" Then
  Console.WriteLine " same in #If: 2 ^ - - 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ - - 2"
#End If
  Console.WriteText CStr(2 ^ - - 2 ^ 2)
#If CStr(2 ^ - - 2 ^ 2) = "16" Then
  Console.WriteLine " same in #If: 2 ^ - - 2 ^ 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ - - 2 ^ 2"
#End If
  Console.WriteText CStr(2 ^ + 3 ^ 2)
#If CStr(2 ^ + 3 ^ 2) = "512" Then
  Console.WriteLine " same in #If: 2 ^ + 3 ^ 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ + 3 ^ 2"
#End If
  Console.WriteText CStr(2 ^ -1 ^ 2 * 3)
#If CStr(2 ^ -1 ^ 2 * 3) = "1.5" Then
  Console.WriteLine " same in #If: 2 ^ -1 ^ 2 * 3"
#Else
  Console.WriteLine " differs in #If: 2 ^ -1 ^ 2 * 3"
#End If
  Console.WriteText CStr(3 ^ 2 ^ -1 ^ 2)
#If CStr(3 ^ 2 ^ -1 ^ 2) = "0.111111111111111" Then
  Console.WriteLine " same in #If: 3 ^ 2 ^ -1 ^ 2"
#Else
  Console.WriteLine " differs in #If: 3 ^ 2 ^ -1 ^ 2"
#End If
  Console.WriteText CStr(-2 ^ -2 ^ 2)
#If CStr(-2 ^ -2 ^ 2) = "-0.0625" Then
  Console.WriteLine " same in #If: -2 ^ -2 ^ 2"
#Else
  Console.WriteLine " differs in #If: -2 ^ -2 ^ 2"
#End If
  Console.WriteText CStr(2 ^ - 1 ^ 2 + 1)
#If CStr(2 ^ - 1 ^ 2 + 1) = "1.5" Then
  Console.WriteLine " same in #If: 2 ^ - 1 ^ 2 + 1"
#Else
  Console.WriteLine " differs in #If: 2 ^ - 1 ^ 2 + 1"
#End If
  Console.WriteText CStr(2 ^ Not 0 ^ 2)
#If CStr(2 ^ Not 0 ^ 2) = "0.5" Then
  Console.WriteLine " same in #If: 2 ^ Not 0 ^ 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ Not 0 ^ 2"
#End If
  Console.WriteText CStr(2 ^ 3 ^ 2)
#If CStr(2 ^ 3 ^ 2) = "64" Then
  Console.WriteLine " same in #If: 2 ^ 3 ^ 2"
#Else
  Console.WriteLine " differs in #If: 2 ^ 3 ^ 2"
#End If
#If P = 0.001953125 Then
  Console.WriteLine "#Const P = 2 ^ -3 ^ 2 is 0.001953125"
#Else
  Console.WriteLine "#Const P differs"
#End If
End Sub
