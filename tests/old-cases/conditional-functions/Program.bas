Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If Len("abc") = 3 Then
  Console.WriteLine "len T"
#Else
  Console.WriteLine "len F"
#End If
#If LenB("abc") = 6 Then
  Console.WriteLine "lenb T"
#Else
  Console.WriteLine "lenb F"
#End If
#If Abs(-2) = 2 Then
  Console.WriteLine "abs T"
#Else
  Console.WriteLine "abs F"
#End If
#If Sgn(-2) = -1 Then
  Console.WriteLine "sgn T"
#Else
  Console.WriteLine "sgn F"
#End If
#If Int(2.5) = 2 Then
  Console.WriteLine "int T"
#Else
  Console.WriteLine "int F"
#End If
#If Fix(-2.5) = -2 Then
  Console.WriteLine "fix T"
#Else
  Console.WriteLine "fix F"
#End If
#If CInt(2.5) = 2 Then
  Console.WriteLine "cint T"
#Else
  Console.WriteLine "cint F"
#End If
#If CLng("5") = 5 Then
  Console.WriteLine "clng T"
#Else
  Console.WriteLine "clng F"
#End If
#If CStr(5) = "5" Then
  Console.WriteLine "cstr T"
#Else
  Console.WriteLine "cstr F"
#End If
#If Len(Undef) = 1 Then
  Console.WriteLine "lenvar T"
#Else
  Console.WriteLine "lenvar F"
#End If
#If Len(K) = 0 Then
  Console.WriteLine "lenk T"
#Else
  Console.WriteLine "lenk F"
#End If
#If CBool(1) Then
  Console.WriteLine "cbool T"
#Else
  Console.WriteLine "cbool F"
#End If
End Sub
