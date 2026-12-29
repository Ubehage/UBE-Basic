Attribute VB_Name = "Module1"
Option Explicit

Public Ended As Long

Private Function Give(ByVal Index As Long) As Object
  If ((Index Mod 2) = 0) Then Set Give = New Kid Else Set Give = New Other
End Function

Function Main() As Long
  Dim O As Object
  Dim K As Kid
  Dim Index As Long
  Dim Failed As Long

  On Error Resume Next
  For Index = 1 To 2000000
    Set O = New Kid
    Set K = O
    Set K = Give(Index)
    If (Err.Number = 13) Then Failed = (Failed + 1)
    Err.Clear
  Next Index
  Set O = Nothing
  Set K = Nothing
  If (Failed <> 1000000) Then
    Main = 1
  ElseIf (Ended <> 4000000) Then
    Main = 2
  End If
End Function
