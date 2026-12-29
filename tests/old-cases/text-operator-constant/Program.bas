Option Explicit

Const K1 = "1" + 5
Const K2 = "12" > 3
Const K3 = -"3"
Const K4 = "3" * "4"
Const K5 = "12" + #1/2/2000#
Const K6 = "True" = True
Const K7 = "12" \ 5
Const K8 = Not "0"
Const K9 = "7" + "12"
Const K10 = "12" * 2@
Const K11 = "12" - 2@
Const K12 = "2000-01-02" = #1/2/2000#
Const K13 = 3 < " 4 "
Const K14 = "&H10" + 1
Const K15 As Long = "2" * "3"
Const K16 = "0" = False
Const K17 = "36527" = #1/2/2000#
Const K18 = "1e3" / 4
Const K19 As Boolean = "0.4" = True

Sub Main()
  Console.Show
  Console.WriteLine "K1 " & TypeName(K1) & " " & K1
  Console.WriteLine "K2 " & TypeName(K2) & " " & K2
  Console.WriteLine "K3 " & TypeName(K3) & " " & K3
  Console.WriteLine "K4 " & TypeName(K4) & " " & K4
  Console.WriteLine "K5 " & TypeName(K5) & " " & K5
  Console.WriteLine "K6 " & TypeName(K6) & " " & K6
  Console.WriteLine "K7 " & TypeName(K7) & " " & K7
  Console.WriteLine "K8 " & TypeName(K8) & " " & K8
  Console.WriteLine "K9 " & TypeName(K9) & " " & K9
  Console.WriteLine "K10 " & TypeName(K10) & " " & K10
  Console.WriteLine "K11 " & TypeName(K11) & " " & K11
  Console.WriteLine "K12 " & TypeName(K12) & " " & K12
  Console.WriteLine "K13 " & TypeName(K13) & " " & K13
  Console.WriteLine "K14 " & TypeName(K14) & " " & K14
  Console.WriteLine "K15 " & TypeName(K15) & " " & K15
  Console.WriteLine "K16 " & TypeName(K16) & " " & K16
  Console.WriteLine "K17 " & TypeName(K17) & " " & K17
  Console.WriteLine "K18 " & TypeName(K18) & " " & K18
  Console.WriteLine "K19 " & TypeName(K19) & " " & K19
End Sub
