VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Box"
Option Explicit

Public Value As Variant
Private mList() As String
Private mFixed(0 To 2) As String
Private mVar As Variant

Private Sub Remake(Items() As String)
  ReDim Items(1 To 3)
  Items(3) = "three"
End Sub

Private Sub Change(V As Variant)
  V = "changed"
End Sub

Private Sub ChangeText(S As String)
  S = "changed"
End Sub

Public Function Bounds() As String
  On Error GoTo Failed
  Bounds = LBound(mList) & " " & UBound(mList)
  Exit Function
Failed:
  Bounds = "error " & Err.Number
End Function

Public Sub Build()
  Remake mList
  mFixed(1) = "one"
  Change mVar
  ChangeText mFixed(2)
End Sub

Public Function Show() As String
  Show = mList(3) & " " & mFixed(1) & " " & mVar & " " & mFixed(2) & " " & UBound(mFixed)
End Function

Public Sub ClearAll()
  Erase mFixed
  Erase mList
  mVar = Empty
End Sub

Public Function Count() As Long
  Count = Len(mFixed(1)) + VarType(mVar)
End Function
