Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

'Adds 1 to what V holds.
Private Sub AddOne(V As Variant)
  On Error Resume Next
  V = V + 1
End Sub

'Makes V "a" or, when it was "a", a longer text.
Private Sub Flip(V As Variant)
  On Error Resume Next
  If (V = "a") Then V = "bb" & V Else V = "a"
End Sub

'Gives V a new object.
Private Sub Swap(V As Variant)
  On Error Resume Next
  Set V = New Kid
End Sub

'Stores text that is no number (error 13 for a Long).
Private Sub StoreBad(V As Variant)
  On Error Resume Next
  V = "x"
End Sub

'Two million calls, each with a Long, a String, an element of an array and an object passed to a ByRef
'Variant parameter itself, and a store that fails: every change reaches the variable, every object ends,
'nothing stays behind.
Function Main() As Long
  Dim I As Long
  Dim L As Long
  Dim Bad As Long
  Dim Failed As Long
  Dim S As String
  Dim K As Kid
  Dim Items(1 To 4) As Long

  Bad = 7
  For I = 1 To 2000000
    AddOne L
    Flip S
    AddOne Items((I Mod 4) + 1)
    Swap K
    StoreBad Bad
    If (Err.Number = 13) Then Failed = (Failed + 1)
    Err.Clear
  Next I
  Set K = Nothing
  If (L <> 2000000) Then
    Main = 1
  ElseIf (S <> "bba") Then
    Main = 2
  ElseIf ((Items(1) <> 500000) Or (Items(4) <> 500000)) Then
    Main = 3
  ElseIf ((Made <> 2000000) Or (Ended <> Made)) Then
    Main = 4
  ElseIf ((Bad <> 7) Or (Failed <> 2000000)) Then
    Main = 5
  End If
End Function
