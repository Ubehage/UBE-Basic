' ReDim of a Variant (0.0.180) leaves nothing behind: arrays of Strings, objects and Variants made, cut down by
' Preserve and replaced, 100000 times within 8 MB (an old block lost at each Preserve needs more). The refused
' ones (errors 9 and 13 keep the old array) are in Refused; an error anywhere else (7: no memory) is the exit code.
Option Explicit
Function Main() As Long
  Dim V As Variant, W As Variant, I As Long, T As Thing
  For I = 1 To 100000
    ReDim V(10) As String
    V(9) = String$(40, "a"): V(1) = "b"
    ReDim Preserve V(3)
    Refused V
    ReDim V(5) As Thing
    Set V(1) = New Thing: Set V(4) = New Thing
    ReDim Preserve V(2)
    ReDim V(4) As Variant
    V(2) = String$(30, "c"): V(3) = V(2): W = V: V(4) = W
    ReDim Preserve V(1)
    Refused V
    V = String$(20, "d")
    Refused V
    ReDim V(2)
    Set T = New Thing
    Set V = T
    ReDim V(1) As Long
    V = Empty: W = Empty
    If (Err.Number <> 0) Then Main = Err.Number: Exit Function
  Next I
  ReDim V(10) As String
  V(10) = "z"
  ReDim Preserve V(2 To 12)
  If (V(12) <> "z") Then Main = 5
End Function
Sub Refused(V As Variant)
  On Error Resume Next
  ReDim Preserve V(1 To 2, 1 To 2)
  If Err.Number = 0 Then Exit Sub
  Err.Clear
  ReDim Preserve V(3 To 1)
  If Err.Number = 0 Then Exit Sub
  Err.Clear
  ReDim Preserve V(2) As Byte
  If Err.Number = 0 Then Exit Sub
  Err.Clear
  ReDim V(3 To 1)
  Err.Clear
End Sub
