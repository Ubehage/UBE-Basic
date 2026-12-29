' ParamArray elements written through (0.0.184) leave nothing behind: Strings, a Variant holding a String, an
' array and an object, an object variable, an element of a Variant's array, a whole String array, elements passed
' on (another ParamArray, a ByRef Variant), Mid, W = P, and a refused store (13), 100000 times within 8 MB.
' The refused ones are checked in Refusal; an error anywhere else (7: no memory) is the exit code.
Option Explicit
Dim Wrong As Long
Function Main() As Long
  On Error Resume Next
  Dim I As Long
  Dim S As String
  Dim V As Variant
  Dim W As Variant
  Dim L As Long
  Dim O As Thing
  Dim D() As String
  Dim H As Variant
  For I = 1 To 100000
    S = String$(30, "a")
    V = String$(40, "b")
    Texts S, V
    V = Array(String$(20, "c"), 1)
    Inner V
    Set O = Nothing
    Objects O, V
    ReDim D(2)
    D(1) = String$(25, "d")
    Arrays D
    H = Array(String$(10, "e"), 2)
    Texts H(0), H(1)
    Forward S, V
    Mid1 S, V, L
    L = 1
    Refused L, H(1)
    Whole S, V
  Next I
  Main = Wrong
End Function
Sub Refusal(ByVal Wanted As Long)
  If (Err.Number <> Wanted) Then Wrong = (1000 + Err.Number)
  Err.Clear
End Sub
Sub Texts(ParamArray P())
  On Error Resume Next
  P(0) = P(0) & String$(10, "x")
  P(1) = P(0) & P(1)
End Sub
Sub Inner(ParamArray P())
  On Error Resume Next
  P(0)(0) = String$(15, "y")
  P(0)(1) = P(0)(0) & "z"
End Sub
Sub Objects(ParamArray P())
  On Error Resume Next
  Set P(0) = New Thing
  Set P(1) = New Thing
  Set P(0) = P(1)
End Sub
Sub Arrays(ParamArray P())
  On Error Resume Next
  Dim T() As String
  P(0)(1) = String$(12, "f")
  ReDim T(3)
  T(2) = String$(8, "g")
  P(0) = T
End Sub
Sub Forward(ParamArray P())
  On Error Resume Next
  Texts P(0), P(1)
  AddText P(0)
End Sub
Sub AddText(R As Variant)
  On Error Resume Next
  R = R & "w"
End Sub
Sub Mid1(ParamArray P())
  On Error Resume Next
  Mid(P(0), 1, 1) = "M"
  Mid(P(1), 1, 1) = "N"
  Mid(P(2), 1, 1) = "O"
End Sub
Sub Refused(ParamArray P())
  On Error Resume Next
  P(0) = String$(20, "h")
  Refusal 13
  P(1) = String$(20, "i")
  Refusal 0
End Sub
Sub Whole(ParamArray P())
  On Error Resume Next
  Dim W As Variant
  W = P
  W(0) = W(0) & "v"
End Sub
