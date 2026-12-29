' An Optional default of 85983232 characters (82 doubled 20 times) of a Function that 6 other modules call: its data
' is in the program once (string-const-default-modules).
Option Explicit
Private Const K0 = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789abcdefghijklmnopqrstuvwxyz0123456789"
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
Private Const K14 = K13 & K13
Private Const K15 = K14 & K14
Private Const K16 = K15 & K15
Private Const K17 = K16 & K16
Private Const K18 = K17 & K17
Private Const K19 = K18 & K18
Private Const K20 = K19 & K19

Public Function Size(Optional ByVal S As String = K20) As Long
  Size = Len(S)
  If (Mid$(S, 85983231, 2) <> "89") Then Size = -1
End Function

Sub Main()
  Console.Show
  Console.WriteLine CStr(Size())
  Console.WriteLine CStr(Size2())
  Console.WriteLine CStr(Size3())
  Console.WriteLine CStr(Size4())
  Console.WriteLine CStr(Size5())
  Console.WriteLine CStr(Size6())
  Console.WriteLine CStr(Size7())
End Sub
