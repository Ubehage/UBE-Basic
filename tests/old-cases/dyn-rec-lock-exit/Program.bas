Type TR
  L As Long
End Type

Dim A() As TR
Dim E As Long

Sub RaiseIn()
  With A(1)
    .L = 3
    Err.Raise 5
  End With
End Sub

Sub JumpOut()
  On Error Resume Next
  With A(2)
    .L = 4
    GoTo Out
  End With
Out:
  Err.Clear
  ReDim Preserve A(1 To 5)
  E = Err.Number
End Sub

Function Main() As Long
  Dim R As Long
  On Error Resume Next
  ReDim A(1 To 3)
  RaiseIn
  R = Err.Number
  Err.Clear
  ReDim Preserve A(1 To 4)
  R = (R * 10) + UBound(A) + Err.Number
  JumpOut
  R = (R * 100) + E
  Err.Clear
  ReDim Preserve A(1 To 6)
  R = (R * 10) + UBound(A) + Err.Number
  Main = R
End Function
