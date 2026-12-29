Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Public Type Pair
  N As Long
  K As Kid
End Type

Private Sub MakeCycle(ByVal Kind As Long)
  Dim A As Kid
  Dim B As Kid
  Set A = New Kid
  Set B = New Kid
  Select Case Kind
    Case 0
      Set A.Partner = B
      Set B.Partner = A
    Case 1
      Set A.Held = B
      Set B.Held = A
    Case 2
      A.Keep 1, B
      B.Keep 2, A
    Case 3
      A.Keep 3, B
      B.Keep 3, A
    Case Else
      Set A.Partner = A
      Set B.Partner = A
  End Select
End Sub

Function Main() As Long
  Dim I As Long
  For I = 1 To 300000
    MakeCycle (I Mod 5)
  Next I
  If (Made <> 600000) Then
    Main = 1
  ElseIf (Ended < 580000) Then
    Main = 2
  End If
End Function
