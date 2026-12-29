' The Mid statement on a Variant and Join of a Variant array (0.0.106) leave no String behind, also when they
' fail (Null: error 94; start 0: error 5), 300000 times within 32 MB.
Option Explicit
Sub Main()
  Dim V As Variant, A(2) As Variant, S As String, I As Long, N As Variant
  On Error Resume Next
  N = Null
  A(0) = String$(300, "a"): A(1) = 12345: A(2) = 2.5
  For I = 1 To 300000
    V = I * 1000: Mid(V, 1, 1) = "x"
    V = String$(200, "b"): Mid$(V, 0) = "y"
    V = 3.5: Mid(V, 1) = N
    S = Join(A, String$(10, "-"))
    A(1) = N: S = Join(A): A(1) = 12345
  Next I
  On Error GoTo 0
  If Len(S) = 0 Then Err.Raise 6
End Sub
