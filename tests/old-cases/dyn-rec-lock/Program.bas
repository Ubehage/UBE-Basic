Type TR
  L As Long
  S As String
End Type

Dim A() As TR
Dim E As Long

Sub Touch(X As Long)
  On Error Resume Next
  ReDim Preserve A(1 To 6)
  E = (E * 100) + Err.Number
  X = 99
End Sub

Sub TouchRec(R As TR)
  On Error Resume Next
  ReDim Preserve A(1 To 6)
  E = (E * 100) + Err.Number
  R.L = 98
End Sub

Sub Leave()
  With A(1)
    .L = 3
    Exit Sub
  End With
End Sub

Function Main() As Long
  Dim R As Long
  Dim I As Long
  On Error Resume Next
  ReDim A(1 To 3)
  With A(2)
    .L = 3
    ReDim Preserve A(1 To 7)
    E = Err.Number
    .L = 4
  End With
  R = A(2).L + UBound(A)
  Err.Clear
  ReDim Preserve A(1 To 4)
  R = (R * 10) + UBound(A) + Err.Number
  Touch A(1).L
  R = (R * 100) + A(1).L
  TouchRec A(2)
  R = (R * 100) + A(2).L
  Leave
  Err.Clear
  ReDim Preserve A(1 To 2)
  R = (R * 10) + UBound(A) + Err.Number
  For I = 1 To 100000
    With A(1)
      .L = I
    End With
  Next I
  Err.Clear
  Erase A
  R = (R * 10) + Err.Number
  Main = R + (E - 101010)
End Function
