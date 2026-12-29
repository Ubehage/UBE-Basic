' The Mid statement on elements of arrays in Variants (0.0.187) leaves nothing behind: Strings changed, numbers
' made text, nested and an object's field, failures (94 Null, 13 a Long(), 9 outside, 5 a bad start), 200000
' times within 16 MB. An error where none belongs (7: no memory) or a wrong one is the exit code.
Option Explicit
Dim Wrong As Long
Sub Check(ByVal Wanted As Long)
  If (Err.Number <> Wanted) Then Wrong = (1000 + Err.Number)
  Err.Clear
End Sub
Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim W As Variant
  Dim L(2) As Long
  Dim X As New Holder
  For I = 1 To 200000
    W = Array(String$(30, "a"), I, 2.5, Array(String$(20, "b"), 7), Null)
    Mid(W(0), 2, 3) = String$(3, "c")
    Mid(W(1), 1, 1) = "9"
    Mid(W(2), 1) = String$(10, "d")
    Mid(W(3)(0), 5, 2) = "ee"
    Mid(W(3)(1), 1, 1) = "8"
    Check 0
    Mid(W(4), 1, 1) = "x"
    Check 94
    Mid(W(9), 1, 1) = String$(5, "f")
    Check 9
    Mid(W(0), 0, 1) = "g"
    Check 5
    X.V = Array(String$(12, "h"), 3)
    Mid(X.V(1), 1, 1) = String$(4, "i")
    Mid(X.V(0), 1, 1) = "j"
    Check 0
    W = L
    Mid(W(1), 1, 1) = "k"
    Check 13
  Next I
  Main = Wrong
End Function
