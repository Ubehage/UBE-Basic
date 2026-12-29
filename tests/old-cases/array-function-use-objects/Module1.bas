Attribute VB_Name = "Module1"
Option Explicit

Private Kept As Item

Private Function Items() As Item()
  Dim T(1 To 2) As Item
  If Kept Is Nothing Then
    Set Kept = New Item
    Kept.Name = "kept"
  End If
  Set T(1) = Kept
  Set T(2) = New Item
  T(2).Name = "new"
  Items = T
End Function

Private Function Numbers(ByVal Count As Long) As Long()
  Dim T() As Long
  Dim I As Long
  ReDim T(1 To Count)
  For I = 1 To Count
    T(I) = I * 10
  Next I
  Numbers = T
End Function

Sub Main()
  Console.Show
  Items()(1).Run
  Console.WriteLine "twice " & CStr(Items()(2).Twice(21))
  Items()(1).Name = "changed"
  Console.WriteLine "name " & Kept.Name
  Console.WriteLine "nested " & CStr(Numbers(5)(Numbers(2)(1) \ 10 + 1))
  Console.WriteLine "done"
End Sub
