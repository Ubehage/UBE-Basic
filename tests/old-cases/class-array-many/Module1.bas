Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

'Fills an array with new objects, twice as many places each time it is full, until there is no memory left.
Private Function Fill(A() As Class1) As Long
  Dim I As Long
  On Error GoTo Done
  I = LBound(A)
  Do
    If (I > UBound(A)) Then ReDim Preserve A(LBound(A) To (UBound(A) * 2))
    Set A(I) = New Class1
    I = I + 1
  Loop
Done:
  Fill = Err.Number
End Function

Function Main() As Long
  Dim A() As Class1
  Dim B() As Class1
  Dim F(1 To 1000) As Class1
  Dim I As Long
  Dim N As Long
  ReDim A(1 To 200000)
  For I = 1 To 200000
    Set A(I) = New Class1
  Next I
  B = A
  For I = 1 To 200000 Step 997
    If Not (B(I) Is A(I)) Then N = N + 1
  Next I
  If ((N <> 0) Or ((Made - Ended) <> 200000)) Then
    Main = 1
    Exit Function
  End If
  ReDim Preserve A(1 To 50000)
  Erase B
  If ((Made - Ended) <> 50000) Then
    Main = 2
    Exit Function
  End If
  For I = 1 To 1000
    Set F(I) = A(I)
  Next I
  Erase A
  If ((Made - Ended) <> 1000) Then
    Main = 3
    Exit Function
  End If
  Erase F
  If ((Made - Ended) <> 0) Then
    Main = 4
    Exit Function
  End If
  N = Made
  ReDim A(1 To 1024)
  If (Fill(A) <> 7) Then
    Main = 5
  ElseIf ((Made - N) < 100000) Then
    Main = 6
  Else
    Erase A
    If ((Made - Ended) <> 0) Then Main = 7
  End If
End Function
