Attribute VB_Name = "Module2"
'Uses Module1's Public PerThread array (perthread-basic).
Option Explicit

Public Sub FillItems()
  ReDim Items(0 To 1)
  Items(0) = "a"
  Items(1) = "b"
  ReDim Preserve Module1.Items(0 To 2)
  Items(2) = "z"
End Sub

Public Function ItemCount() As Long
  ItemCount = UBound(Module1.Items) - LBound(Items) + 1
End Function
