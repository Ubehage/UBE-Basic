' Elements of an object's Variant field (0.0.185) leave nothing behind: Strings read and stored, objects Set,
' an object a call makes (Make().V(1)), an element's object (H(1).V(1)), stores that fail (9: outside the
' bounds; 91: Nothing), 200000 times within 16 MB. Each object the statement holds while it works on the
' field is let go at its end. An error where none belongs (7: no memory) or a wrong one is the exit code.
Option Explicit
Dim Wrong As Long
Function Make() As Holder
  On Error Resume Next
  Set Make = New Holder
  Make.V = Array(String$(20, "m"), 2)
End Function
Sub Check(ByVal Wanted As Long)
  If (Err.Number <> Wanted) Then Wrong = (1000 + Err.Number)
  Err.Clear
End Sub
Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim S As String
  Dim X As Holder
  Dim N As Holder
  Dim H(1) As Holder
  For I = 1 To 200000
    Set X = New Holder
    X.V = Array(String$(30, "a"), 1, 2)
    X.V(1) = String$(25, "b")
    S = X.V(0) & X.V(1)
    Set X.V(2) = New Thing
    Set X.V(2) = Nothing
    S = Make().V(0)
    Make().V(1) = String$(10, "c")
    Set H(1) = X
    H(1).V(0) = String$(15, "d")
    S = H(1).V(0)
    Check 0
    X.V(9) = String$(10, "e")
    Check 9
    N.V(0) = String$(10, "f")
    Check 91
    S = N.V(0)
    Check 91
  Next I
  Main = Wrong
End Function
