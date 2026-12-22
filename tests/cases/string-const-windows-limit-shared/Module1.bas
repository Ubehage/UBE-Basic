' P (819200 characters) is used in Module2 to Module12: its data is in the program once (string-const-windows-limit-shared).
Option Explicit
Private Const K0 = "0123456789012345678901234567890123456789012345678901234567890123456789012345678901234567890123456789"
Private Const K1 = K0 & K0
Private Const K2 = K1 & K1
Private Const K3 = K2 & K2
Private Const K4 = K3 & K3
Private Const K5 = K4 & K4
Private Const K6 = K5 & K5
Private Const K7 = K6 & K6
Private Const K8 = K7 & K7
Private Const K9 = K8 & K8
Private Const K10 = K9 & K9
Private Const K11 = K10 & K10
Private Const K12 = K11 & K11
Private Const K13 = K12 & K12
Public Const P = K13

Function Main() As Long
  Main = (Use2() + Use3() + Use4() + Use5() + Use6() + Use7() + Use8() + Use9() + Use10() + Use11() + Use12())
End Function
