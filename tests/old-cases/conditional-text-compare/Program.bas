Attribute VB_Name = "Program"
Option Explicit
#Const S1 = "abc"
#Const SU = "ABC"
Sub Main()
  Console.Show
#If Undef & "x" = "0x" Then
  Console.WriteLine "ucat0x T"
#Else
  Console.WriteLine "ucat0x F"
#End If
#If Undef = "0" Then
  Console.WriteLine "uisstr0 T"
#Else
  Console.WriteLine "uisstr0 F"
#End If
#If Undef = "a" Then
  Console.WriteLine "ueqs T"
#Else
  Console.WriteLine "ueqs F"
#End If
#If Undef < "a" Then
  Console.WriteLine "undlt T"
#Else
  Console.WriteLine "undlt F"
#End If
#If "a" < "B" Then
  Console.WriteLine "alb T"
#Else
  Console.WriteLine "alb F"
#End If
#If "B" < "a" Then
  Console.WriteLine "ablt T"
#Else
  Console.WriteLine "ablt F"
#End If
#If S1 = SU Then
  Console.WriteLine "s1su T"
#Else
  Console.WriteLine "s1su F"
#End If
#If S1 < "abd" Then
  Console.WriteLine "s1lt T"
#Else
  Console.WriteLine "s1lt F"
#End If
#If "a" = "A" Then
  Console.WriteLine "aeq T"
#Else
  Console.WriteLine "aeq F"
#End If
#If Win16 Then
  Console.WriteLine "win16 T"
#Else
  Console.WriteLine "win16 F"
#End If
#If Win32 Then
  Console.WriteLine "win32 T"
#Else
  Console.WriteLine "win32 F"
#End If
#If Win64 Then
  Console.WriteLine "win64 T"
#Else
  Console.WriteLine "win64 F"
#End If
#If Mac Then
  Console.WriteLine "mac T"
#Else
  Console.WriteLine "mac F"
#End If
#If Vba6 Then
  Console.WriteLine "vba6 T"
#Else
  Console.WriteLine "vba6 F"
#End If
#If VBA7 Then
  Console.WriteLine "vba7 T"
#Else
  Console.WriteLine "vba7 F"
#End If
#If UBE Then
  Console.WriteLine "ube T"
#Else
  Console.WriteLine "ube F"
#End If
#If win32 = -1 Then
  Console.WriteLine "w32l T"
#Else
  Console.WriteLine "w32l F"
#End If
#If "true" = True Then
  Console.WriteLine "strtruec T"
#Else
  Console.WriteLine "strtruec F"
#End If
#If 1 = "1.0" Then
  Console.WriteLine "num1str T"
#Else
  Console.WriteLine "num1str F"
#End If
#If True = 1 Then
  Console.WriteLine "bnum T"
#Else
  Console.WriteLine "bnum F"
#End If
#If True + True = -2 Then
  Console.WriteLine "bsum T"
#Else
  Console.WriteLine "bsum F"
#End If
#If (1 < 2) = True Then
  Console.WriteLine "cmpbool T"
#Else
  Console.WriteLine "cmpbool F"
#End If
#If 2.5 = "2.5" Then
  Console.WriteLine "dstr T"
#Else
  Console.WriteLine "dstr F"
#End If
#If -7 Mod 3 = -1 Then
  Console.WriteLine "negmod T"
#Else
  Console.WriteLine "negmod F"
#End If
#If -7 \ 2 = -3 Then
  Console.WriteLine "intdivneg T"
#Else
  Console.WriteLine "intdivneg F"
#End If
#If 1 / 4 = 0.25 Then
  Console.WriteLine "dbldiv T"
#Else
  Console.WriteLine "dbldiv F"
#End If
#If 5 \ 2.5 = 2 Then
  Console.WriteLine "round T"
#Else
  Console.WriteLine "round F"
#End If
#If 2 ^ -1 = 0.5 Then
  Console.WriteLine "pow T"
#Else
  Console.WriteLine "pow F"
#End If
#If Not "0" Then
  Console.WriteLine "nots T"
#Else
  Console.WriteLine "nots F"
#End If
#If 1 & 2 = 12 Then
  Console.WriteLine "amp2 T"
#Else
  Console.WriteLine "amp2 F"
#End If
#If 1 < 2 < 3 Then
  Console.WriteLine "cmpchain T"
#Else
  Console.WriteLine "cmpchain F"
#End If
End Sub
