Type TI
  L As Long
End Type

Type TT
  V() As Long
  S() As String
  Q() As TI
End Type

Dim R As TT
Dim O As TT
Dim E As Long

Sub Touch(X As Long)
  On Error Resume Next
  ReDim Preserve R.V(1 To 6)
  E = (E * 100) + Err.Number
  Erase R.V
  E = (E * 100) + Err.Number
  Err.Clear
  R = O
  E = (E * 100) + Err.Number
  X = 5
End Sub

Function Grow() As Long
  ReDim Preserve R.V(1 To 8)
  Grow = 3
End Function

Function Main() As Long
  Dim T As Long
  Dim F As Long
  On Error Resume Next
  ReDim R.V(1 To 2)
  ReDim O.V(1 To 7)
  Touch R.V(1)
  T = UBound(R.V)
  With R
    .V(2) = Grow()
    T = (T * 10) + .V(2) + UBound(.V) - 8
  End With
  ReDim R.S(1 To 2)
  R.S(1) = "abc"
  Mid$(R.S(1), 2) = "X"
  T = (T * 10) + Len(R.S(1))
  ReDim R.Q(1 To 2)
  With R.Q(2)
    .L = 1
    Err.Clear
    ReDim R.Q(1 To 4)
    F = Err.Number
  End With
  If (F = 10) Then
    T = (T * 10) + 1
  Else
    T = T * 10
  End If
  Err.Clear
  ReDim R.Q(1 To 4)
  T = (T * 10) + UBound(R.Q) + Err.Number
  Main = (T * 1000) + (E \ 1000)
End Function
