' Members of objects in Variant elements stored through one and more names (late binding, 0.0.190), 100000
' rounds within 16 MB (a lost text of 200 characters a round would need 40 MB), with failing stores too: every
' object made ends. The exit code is 0, or what went wrong.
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
  V(0).X = I
  Set V(0).Inner = New Thing
  V(0).Inner.X = I
  If (V(0).Inner.X <> I) Then Round = 2
  A(1) = Array(New Thing)
  A(1)(0).Inner = String$(200, "x") & CStr(I)
  H(1).V = Array(New Thing)
  Set H(1).V(0).Inner = New Thing
  H(1).V(0).Inner.X = I
  On Error Resume Next
  V(5).X = 1
  If (Err.Number <> 9) Then Round = 3
  Err.Clear
  V(1).Nope = 1
  If (Err.Number <> 438) Then Round = 4
  Err.Clear
  V(0).Inner.Inner.X = 1
  If (Err.Number <> 424) Then Round = 5
  Exit Function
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
