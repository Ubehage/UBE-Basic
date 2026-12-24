' ReDim of the Variant in an element of an array of records (0.0.186) leaves nothing behind: arrays of Strings
' and objects made, kept by Preserve and replaced, a bound that erases H (error 9) or makes it larger, As New,
' 100000 times within 16 MB. An error where none belongs (7: no memory) or a wrong one is the exit code.
Option Explicit
Private Type R
  V As Variant
  A() As String
End Type
Dim H() As R
Dim Wrong As Long
Function Gone() As Long
  On Error Resume Next
  Erase H
  Gone = 2
End Function
Function Grow() As Long
  On Error Resume Next
  ReDim H(6)
  Grow = 2
End Function
Sub Check(ByVal Wanted As Long)
  If (Err.Number <> Wanted) Then Wrong = (1000 + Err.Number)
  Err.Clear
End Sub
Function Main() As Long
  On Error Resume Next
  Dim I As Long
  For I = 1 To 100000
    ReDim H(3)
    ReDim H(2).V(4) As String
    H(2).V(1) = String$(30, "a")
    ReDim Preserve H(2).V(6)
    H(2).V(6) = String$(20, "b")
    ReDim H(1).V(2) As Thing
    Set H(1).V(0) = New Thing
    ReDim H(1).V(1) As New Thing
    ReDim H(2).A(3)
    H(2).A(1) = String$(25, "c")
    ReDim H(2).V(Grow())
    H(2).V(1) = String$(10, "d")
    ReDim Preserve H(2).A(Grow())
    Check 0
    ReDim H(2).V(Gone())
    Check 9
    ReDim H(3)
    ReDim H(2).A(Gone())
    Check 9
  Next I
  Main = Wrong
End Function
