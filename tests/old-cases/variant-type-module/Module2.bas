' The other module: Item of Module1, and a Private Type of its own with a Variant.
Option Explicit
Private Type Pair
  Key As Variant
  Count As Long
End Type

Public Sub Bump(It As Item)
  It.Value = It.Value + 1
End Sub

Public Function MakeItem(ByVal Name As String, ByVal Value As Variant) As Item
  MakeItem.Name = Name
  MakeItem.Value = Value
End Function

Public Function Described() As String
  Dim P As Pair
  Dim It As Item
  P.Key = "k"
  It = MakeItem("in", True)
  Described = P.Key & " " & It.Name & " " & It.Value & " " & VarType(It.Value)
End Function
