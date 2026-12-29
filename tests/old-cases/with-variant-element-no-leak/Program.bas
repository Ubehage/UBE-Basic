' With on elements of the array a Variant holds (0.0.191), 100000 rounds within 16 MB (a lost text of 200
' characters a round would need 40 MB), with failing values and members too: every object made ends, and the
' element keeps its object. The exit code is 0, or what went wrong.
Option Explicit
Type Holder
  V As Variant
End Type
Public Ended As Long

Function Round(ByVal I As Long, H() As Holder) As Long
  Dim V As Variant
  Dim A(1) As Variant
  On Error GoTo Failed
  V = Array(New Thing, New Thing)
  With V(0)
    .X = I
    Set .Inner = New Thing
    .Inner.X = I
    If (.Inner.X <> I) Then Round = 2
    .Inner.Inner = String$(200, "x") & CStr(I)
  End With
  If (V(0).X <> I) Then Round = 7
  A(1) = Array(New Thing)
  With A(1)(0)
    .Inner = String$(200, "y") & CStr(I)
  End With
  H(1).V = Array(New Thing)
  With H(1).V(0)
    Set .Inner = New Thing
    With .Inner
      .X = I
    End With
  End With
  On Error Resume Next
  With V(5)
    If (Err.Number <> 9) Then Round = 3
    .X = 1
    If (Err.Number <> 91) Then Round = 3
  End With
  Err.Clear
  With V(1)
    .Nope = 1
    If (Err.Number <> 438) Then Round = 4
    Err.Clear
    .Inner.Inner.X = 1
    If (Err.Number <> 424) Then Round = 5
    Exit Function
  End With
Failed:
  Round = 1
End Function

Function Main() As Long
  Dim H(2) As Holder
  Dim I As Long
  Dim Code As Long
  For I = 1 To 100000
    Code = Round(I, H)
    If (Code <> 0) Then
      Main = Code
      Exit Function
    End If
  Next I
  Erase H
  If (Ended <> 600000) Then Main = 6
End Function
