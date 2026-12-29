Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Private Type Pair
  First As Class1
  Text As String
  Second As Class1
End Type

'Fills an array of records with new objects and Strings, twice as many places each time it is full, until there
'is no memory left.
Private Function Fill(A() As Pair) As Long
  Dim I As Long
  On Error GoTo Done
  I = LBound(A)
  Do
    If (I > UBound(A)) Then ReDim Preserve A(LBound(A) To (UBound(A) * 2))
    Set A(I).First = New Class1
    A(I).Text = String$(20, "x")
    Set A(I).Second = A(I).First
    I = I + 1
  Loop
Done:
  Fill = Err.Number
End Function

Function Main() As Long
  Dim A() As Pair
  Dim B() As Pair
  Dim R As Pair
  Dim I As Long
  Dim N As Long
  Dim E As Long
  ReDim A(1 To 100000)
  For I = 1 To 100000
    Set A(I).First = New Class1
    Set A(I).Second = A(I).First
    A(I).Text = "t" & I
  Next I
  B = A
  For I = 1 To 100000 Step 997
    If Not (B(I).First Is A(I).Second) Then N = N + 1
    R = B(I)
  Next I
  If ((N <> 0) Or ((Made - Ended) <> 100000)) Then
    Main = 1
    Exit Function
  End If
  Erase A
  If ((Made - Ended) <> 100000) Then
    Main = 2
    Exit Function
  End If
  Erase B
  If ((Made - Ended) <> 1) Then
    Main = 3
    Exit Function
  End If
  Set R.First = Nothing
  Set R.Second = Nothing
  N = Made
  ReDim A(1 To 1024)
  If (Fill(A) <> 7) Then
    Main = 4
    Exit Function
  End If
  If ((Made - N) < 50000) Then
    Main = 5
    Exit Function
  End If
  'A copy of them all, with no memory left for it.
  On Error Resume Next
  B = A
  E = Err.Number
  On Error GoTo 0
  If ((E <> 7) And (E <> 0)) Then
    Main = 6
    Exit Function
  End If
  Erase A
  Erase B
  If ((Made - Ended) <> 0) Then Main = 7
End Function
