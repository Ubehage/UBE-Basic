Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Private Function Make() As Class1
  Set Make = New Class1
End Function

Private Function Pass(ByVal X As Class1, Y As Class1) As Class1
  Set Pass = X
  Set Y = Nothing
End Function

Private Function Full() As Long
  Dim X As Class1
  Dim Head As Class1
  On Error GoTo Done
  Do
    Set X = New Class1
    Set X.Other = Head
    Set Head = X
  Loop
Done:
  Full = Err.Number
  Set X = Nothing
  Set Head = Nothing
End Function

Function Main() As Long
  Dim X As Class1
  Dim Y As Class1
  Dim I As Long
  Dim N As Long
  For I = 1 To 1000000
    N = N + Make().One
  Next I
  For I = 1 To 1000000
    Set Y = New Class1
    Set X = Pass(New Class1, Y)
  Next I
  For I = 1 To 1000000
    If Make().One = 1 Then N = N + 1
    Make
  Next I
  If ((N <> 2000000) Or ((Made - Ended) <> 1)) Then
    Main = 1
    Exit Function
  End If
  Set X = Nothing
  N = Full()
  If (N <> 7) Then
    Main = 2
  ElseIf ((Made - Ended) <> 0) Then
    Main = 3
  ElseIf (Made < 5000100) Then
    Main = 4
  End If
End Function
