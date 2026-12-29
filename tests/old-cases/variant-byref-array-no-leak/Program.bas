' Arrays passed themselves to ByRef Variant parameters (0.0.181) leave nothing behind: a String() replaced,
' grown, erased and refused (458, 10), elements of a Variant's arrays stored through (Strings, objects, a Variant
' holding an array), and new values for a Variant while its element is passed (error 10, 0.0.182: a String, an
' object, arrays and a Variant given back), 100000 times within 8 MB. The refused ones are in Refused and Drop;
' an error anywhere else (7: no memory) is the exit code.
Option Explicit
Dim V As Variant
Dim R As Variant
Dim Wrong As Long
Function Main() As Long
  Dim I As Long
  Dim F(1 To 3) As String
  Dim D() As String
  Dim W As Variant
  For I = 1 To 100000
    ReDim D(2)
    D(1) = String$(30, "a")
    Replace D
    Grow D
    Clear D
    Clear F
    Refused D, F
    ReDim V(3) As String
    V(2) = String$(20, "b")
    Text V(2)
    ReDim V(1) As Object
    SetObject V(1)
    ReDim V(2) As Variant
    V(1) = D
    Grow V(1)
    W = V
    Drop V(0)
    V = Empty: W = Empty
    If (Err.Number <> 0) Then Main = Err.Number: Exit Function
    If (Wrong <> 0) Then Main = Wrong: Exit Function
  Next I
End Function
Sub Replace(P As Variant)
  Dim T(1 To 4) As String
  T(4) = String$(25, "c")
  P = T
End Sub
Sub Grow(P As Variant)
  ReDim Preserve P(1 To 8)
  P(8) = String$(10, "d")
End Sub
Sub Clear(P As Variant)
  P(1) = "e"
  Erase P
End Sub
Sub Refused(P As Variant, Q As Variant)
  Dim T(1 To 2) As String
  On Error Resume Next
  P = String$(5, "f")
  Q = T
  Err.Clear
End Sub
Sub Text(P As Variant)
  P = P & String$(15, "g")
End Sub
Sub SetObject(P As Variant)
  Set P = New Thing
End Sub
Sub Drop(P As Variant)
  Dim T(1 To 3) As String
  On Error Resume Next
  T(2) = String$(9, "t")
  R = Array(String$(11, "r"), 1)
  V = String$(20, "h")
  Refusal
  Set V = New Thing
  Refusal
  V = T
  Refusal
  V = Array(String$(10, "a"), 2)
  Refusal
  V = R
  Refusal
  R = Empty
  P = String$(12, "h")
End Sub
'Each new value for V is refused while V(0) is passed: anything but error 10 (0: stored; 7: no memory) is kept
'in Wrong, which Main returns.
Sub Refusal()
  If (Err.Number <> 10) Then Wrong = (1000 + Err.Number)
  Err.Clear
End Sub
