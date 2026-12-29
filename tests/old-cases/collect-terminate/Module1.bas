Attribute VB_Name = "Module1"
Option Explicit

Public Saved As Kid
Public Extra As Kid
Public Ended As Long

Private Sub MakeCycle(ByVal I As Long)
  Dim A As Kid
  Dim B As Kid
  Set A = New Kid
  Set B = New Kid
  A.Name = "a" & CStr(I)
  B.Name = "b" & CStr(I)
  Set A.Partner = B
  Set B.Partner = A
End Sub

Function Main() As Long
  Dim I As Long
  For I = 1 To 200000
    MakeCycle I
  Next I
  If (Ended < 380000) Then
    Main = 1
  ElseIf (Saved Is Nothing) Then
    Main = 2
  ElseIf (Len(Saved.Name) <> 0) Then
    Main = 3
  ElseIf Not (Saved.Partner Is Nothing) Then
    Main = 4
  Else
    Saved.Name = "again"
    If (Saved.Name <> "again") Then Main = 5
  End If
End Function
