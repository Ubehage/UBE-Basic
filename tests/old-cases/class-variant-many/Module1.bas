Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Private Function MakeV() As Variant
  Set MakeV = New Class1
End Function

Private Function Kind(ByVal V As Variant) As Long
  Kind = VarType(V)
End Function

Private Function Count(ParamArray A() As Variant) As Long
  Count = (UBound(A) + 1)
End Function

'Calls with X in Variants of the calls' own, a million times, each failing after them (error 11).
Private Function Failing(ByVal X As Class1) As Long
  Dim I As Long
  Dim N As Long
  Dim Zero As Long
  On Error Resume Next
  For I = 1 To 1000000
    N = Count(X, X, (1 \ Zero))
    N = (Kind(X) + Kind(MakeV()) + (1 \ Zero))
  Next I
  Failing = Err.Number
End Function

'Fills an array of Variants with new objects, twice as many places each time it is full, until there is no
'memory left.
Private Function Fill(A() As Variant) As Long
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
  Dim V As Variant
  Dim W As Variant
  Dim X As Class1
  Dim A() As Variant
  Dim I As Long
  Dim N As Long
  For I = 1 To 1000000
    Set V = New Class1
    Set W = V
    Set X = W
    If (Kind(X) <> 9) Then N = N + 1
    If (TypeName(MakeV()) <> "Class1") Then N = N + 1
    If (Count(X, V, MakeV()) <> 3) Then N = N + 1
    Set V = MakeV()
    W = I
  Next I
  If ((N <> 0) Or ((Made - Ended) <> 2)) Then
    Main = 1
    Exit Function
  End If
  If (Failing(X) <> 11) Then
    Main = 2
    Exit Function
  End If
  Set X = Nothing
  V = Empty
  If ((Made - Ended) <> 0) Then
    Main = 3
    Exit Function
  End If
  ReDim A(1 To 100000)
  For I = 1 To 100000
    Set A(I) = New Class1
  Next I
  Erase A
  If ((Made - Ended) <> 0) Then
    Main = 4
    Exit Function
  End If
  ReDim A(1 To 1000)
  If (Fill(A) <> 7) Then
    Main = 5
    Exit Function
  End If
  Erase A
  If ((Made - Ended) <> 0) Then
    Main = 6
    Exit Function
  End If
  Main = 0
End Function
