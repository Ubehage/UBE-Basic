Attribute VB_Name = "Program"
Option Explicit
#Const I1 = 1
#Const S1 = "abc"
#Const D1 = 2.5
#Const B1 = True
#Const H1 = &HFF
#Const N1 = -5
#Const E1 = I1 + 1
#Const C1 = S1 & "d"
#Const F1 = False
#Const M1 = 7 / 2
#Const G1 = 10 \ 3
#Const R1 = 10 Mod 3
#Const P1 = 2 ^ 10
#Const X1 = 6 Xor 3
#Const Q1 = (I1 = 1)
#Const Z1 = 0
Sub Main()
  Console.Show
#If I1 = 1 Then
  Console.WriteLine "i1 T"
#Else
  Console.WriteLine "i1 F"
#End If
#If I1 Then
  Console.WriteLine "i1t T"
#Else
  Console.WriteLine "i1t F"
#End If
#If Z1 Then
  Console.WriteLine "z1 T"
#Else
  Console.WriteLine "z1 F"
#End If
#If S1 = "abc" Then
  Console.WriteLine "s1 T"
#Else
  Console.WriteLine "s1 F"
#End If
#If S1 = "ABC" Then
  Console.WriteLine "s1case T"
#Else
  Console.WriteLine "s1case F"
#End If
#If D1 = 2.5 Then
  Console.WriteLine "d1 T"
#Else
  Console.WriteLine "d1 F"
#End If
#If D1 > 2 Then
  Console.WriteLine "d1b T"
#Else
  Console.WriteLine "d1b F"
#End If
#If B1 Then
  Console.WriteLine "b1 T"
#Else
  Console.WriteLine "b1 F"
#End If
#If B1 = -1 Then
  Console.WriteLine "b1m T"
#Else
  Console.WriteLine "b1m F"
#End If
#If H1 = 255 Then
  Console.WriteLine "h1 T"
#Else
  Console.WriteLine "h1 F"
#End If
#If N1 = -5 Then
  Console.WriteLine "n1 T"
#Else
  Console.WriteLine "n1 F"
#End If
#If E1 = 2 Then
  Console.WriteLine "e1 T"
#Else
  Console.WriteLine "e1 F"
#End If
#If C1 = "abcd" Then
  Console.WriteLine "c1 T"
#Else
  Console.WriteLine "c1 F"
#End If
#If F1 Then
  Console.WriteLine "f1 T"
#Else
  Console.WriteLine "f1 F"
#End If
#If Not F1 Then
  Console.WriteLine "nf1 T"
#Else
  Console.WriteLine "nf1 F"
#End If
#If M1 = 3.5 Then
  Console.WriteLine "m1 T"
#Else
  Console.WriteLine "m1 F"
#End If
#If G1 = 3 Then
  Console.WriteLine "g1 T"
#Else
  Console.WriteLine "g1 F"
#End If
#If R1 = 1 Then
  Console.WriteLine "r1 T"
#Else
  Console.WriteLine "r1 F"
#End If
#If P1 = 1024 Then
  Console.WriteLine "p1 T"
#Else
  Console.WriteLine "p1 F"
#End If
#If X1 = 5 Then
  Console.WriteLine "x1 T"
#Else
  Console.WriteLine "x1 F"
#End If
#If Q1 Then
  Console.WriteLine "q1 T"
#Else
  Console.WriteLine "q1 F"
#End If
#If Q1 = -1 Then
  Console.WriteLine "q1m T"
#Else
  Console.WriteLine "q1m F"
#End If
#If Undef Then
  Console.WriteLine "und T"
#Else
  Console.WriteLine "und F"
#End If
#If Undef = 0 Then
  Console.WriteLine "undz T"
#Else
  Console.WriteLine "undz F"
#End If
#If Undef = "" Then
  Console.WriteLine "unds T"
#Else
  Console.WriteLine "unds F"
#End If
#If Not Undef Then
  Console.WriteLine "undn T"
#Else
  Console.WriteLine "undn F"
#End If
#If Undef = False Then
  Console.WriteLine "undf T"
#Else
  Console.WriteLine "undf F"
#End If
#If Undef < 1 Then
  Console.WriteLine "undlt T"
#Else
  Console.WriteLine "undlt F"
#End If
#If Undef + 1 = 1 Then
  Console.WriteLine "undplus T"
#Else
  Console.WriteLine "undplus F"
#End If
#If Undef & "x" = "x" Then
  Console.WriteLine "undcat T"
#Else
  Console.WriteLine "undcat F"
#End If
#If "10" = 10 Then
  Console.WriteLine "str10 T"
#Else
  Console.WriteLine "str10 F"
#End If
#If 10 = "10" Then
  Console.WriteLine "str10b T"
#Else
  Console.WriteLine "str10b F"
#End If
#If "9" < 10 Then
  Console.WriteLine "strlt T"
#Else
  Console.WriteLine "strlt F"
#End If
#If "9" < "10" Then
  Console.WriteLine "strlt2 T"
#Else
  Console.WriteLine "strlt2 F"
#End If
#If "a" & 1 = "a1" Then
  Console.WriteLine "strcat T"
#Else
  Console.WriteLine "strcat F"
#End If
#If "1" + 1 = 2 Then
  Console.WriteLine "strplus T"
#Else
  Console.WriteLine "strplus F"
#End If
#If "1" + "1" = "11" Then
  Console.WriteLine "strplus2 T"
#Else
  Console.WriteLine "strplus2 F"
#End If
#If I1 And 1 Then
  Console.WriteLine "and1 T"
#Else
  Console.WriteLine "and1 F"
#End If
#If Z1 Or I1 Then
  Console.WriteLine "or1 T"
#Else
  Console.WriteLine "or1 F"
#End If
#If B1 Eqv F1 Then
  Console.WriteLine "eqv T"
#Else
  Console.WriteLine "eqv F"
#End If
#If B1 Imp F1 Then
  Console.WriteLine "imp T"
#Else
  Console.WriteLine "imp F"
#End If
#If -I1 = -1 Then
  Console.WriteLine "neg T"
#Else
  Console.WriteLine "neg F"
#End If
#If (I1 + 1) * 2 = 4 Then
  Console.WriteLine "par T"
#Else
  Console.WriteLine "par F"
#End If
#If I1 <> 2 Then
  Console.WriteLine "cmpne T"
#Else
  Console.WriteLine "cmpne F"
#End If
#If I1 <= 1 Then
  Console.WriteLine "cmple T"
#Else
  Console.WriteLine "cmple F"
#End If
#If I1 >= 1 Then
  Console.WriteLine "cmpge T"
#Else
  Console.WriteLine "cmpge F"
#End If
#If 2 Then
  Console.WriteLine "num2 T"
#Else
  Console.WriteLine "num2 F"
#End If
#If -1 Then
  Console.WriteLine "numneg T"
#Else
  Console.WriteLine "numneg F"
#End If
#If 0.5 Then
  Console.WriteLine "dbl T"
#Else
  Console.WriteLine "dbl F"
#End If
#If "1" Then
  Console.WriteLine "strnum T"
#Else
  Console.WriteLine "strnum F"
#End If
#If "True" Then
  Console.WriteLine "strtrue T"
#Else
  Console.WriteLine "strtrue F"
#End If
#If True Then
  Console.WriteLine "true T"
#Else
  Console.WriteLine "true F"
#End If
#If False Then
  Console.WriteLine "false T"
#Else
  Console.WriteLine "false F"
#End If
#If &O17 = 15 Then
  Console.WriteLine "oct T"
#Else
  Console.WriteLine "oct F"
#End If
#If 5% = 5 Then
  Console.WriteLine "typech T"
#Else
  Console.WriteLine "typech F"
#End If
#If 5& = 5 Then
  Console.WriteLine "typechl T"
#Else
  Console.WriteLine "typechl F"
#End If
#If 5# = 5 Then
  Console.WriteLine "typechd T"
#Else
  Console.WriteLine "typechd F"
#End If
#If 5@ = 5 Then
  Console.WriteLine "typechc T"
#Else
  Console.WriteLine "typechc F"
#End If
#If 5! = 5 Then
  Console.WriteLine "typechs T"
#Else
  Console.WriteLine "typechs F"
#End If
End Sub
