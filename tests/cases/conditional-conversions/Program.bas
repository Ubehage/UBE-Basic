Attribute VB_Name = "Program"
Option Explicit
#Const S1 = "abcd"
#Const I1 = 5
Sub Main()
  Console.Show
#If CByte(5) = 5 Then
  Console.WriteLine "cbyte T"
#Else
  Console.WriteLine "cbyte F"
#End If
#If CDbl("2") = 2 Then
  Console.WriteLine "cdbl T"
#Else
  Console.WriteLine "cdbl F"
#End If
#If CSng(2) = 2 Then
  Console.WriteLine "csng T"
#Else
  Console.WriteLine "csng F"
#End If
#If CCur(2) = 2 Then
  Console.WriteLine "ccur T"
#Else
  Console.WriteLine "ccur F"
#End If
#If CDate(2) = 2 Then
  Console.WriteLine "cdate T"
#Else
  Console.WriteLine "cdate F"
#End If
#If CVar(2) = 2 Then
  Console.WriteLine "cvar T"
#Else
  Console.WriteLine "cvar F"
#End If
#If Len(S1) = 4 Then
  Console.WriteLine "lens T"
#Else
  Console.WriteLine "lens F"
#End If
#If Len(I1) = 1 Then
  Console.WriteLine "leni T"
#Else
  Console.WriteLine "leni F"
#End If
#If LenB(I1) = 2 Then
  Console.WriteLine "lenbi T"
#Else
  Console.WriteLine "lenbi F"
#End If
#If Len(S1 & "x") = 5 Then
  Console.WriteLine "lenexpr T"
#Else
  Console.WriteLine "lenexpr F"
#End If
#If Abs("-3") = 3 Then
  Console.WriteLine "absS T"
#Else
  Console.WriteLine "absS F"
#End If
#If CStr(True) = "True" Then
  Console.WriteLine "cstrb T"
#Else
  Console.WriteLine "cstrb F"
#End If
#If CBool("True") Then
  Console.WriteLine "cbools T"
#Else
  Console.WriteLine "cbools F"
#End If
#If Int(-2.5) = -3 Then
  Console.WriteLine "intneg T"
#Else
  Console.WriteLine "intneg F"
#End If
End Sub
