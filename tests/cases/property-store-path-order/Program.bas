Attribute VB_Name = "Program"
' The order a store through a path of names works out its parts in (0.0.290): left to right, the object, then the
' target's arguments, then the value, early or late bound (the owner's "left to right everywhere"). VB6 (measured
' 2026-12-21) works out the value before the arguments when bound early (getk 1, vl 3, ix 2), and the arguments and
' the value before the object when late (ix 2, vl 4, geto 1).
Option Explicit
Public GH As Holder
Function GetK(ByVal N As Long) As Kid
  Console.WriteLine "getk " & N
  Set GetK = GH.K
End Function
Function GetO(ByVal N As Long) As Object
  Console.WriteLine "geto " & N
  Set GetO = GH.K
End Function
Function Ix(ByVal N As Long) As Long
  Console.WriteLine "ix " & N
  Ix = N
End Function
Function Vl(ByVal N As Long) As Long
  Console.WriteLine "vl " & N
  Vl = N
End Function
Sub Main()
  Console.Show
  Set GH = New Holder
  Set GH.K = New Kid
  GetK(1).W(Ix(2)) = Vl(3)
  Console.WriteLine "o1 " & GH.K.M & GH.K.LastJ
  GetO(1).W(Ix(2)) = Vl(4)
  Console.WriteLine "o2 " & GH.K.M & GH.K.LastJ
  Set GetK(1).OK(Ix(2)) = GetK(3)
  Console.WriteLine "o3 " & GH.K.M
  GH.K.W(Ix(5)) = Vl(6)
  Console.WriteLine "o4 " & GH.K.M & GH.K.LastJ
End Sub
