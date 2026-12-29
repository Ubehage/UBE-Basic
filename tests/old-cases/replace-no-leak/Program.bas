' StrReverse, InStrRev and Replace (0.0.135) leave no String behind, typed or given a Variant, also when they
' fail (Null: error 94; a start of 0: error 5), 300000 times within 32 MB.
Option Explicit
Sub Main()
  Dim S As String, T As String, V As Variant, N As Variant, I As Long, K As Long
  On Error Resume Next
  N = Null
  T = String$(60, "a") & "b"
  For I = 1 To 300000
    S = StrReverse(T & "c") & Replace$(T & "x", "a", "bc") & Replace(T, "a", "", 3, 5)
    K = InStrRev(T & "d", "b" & "d") + InStrRev(T, "a", 10)
    V = T: S = StrReverse(V): S = Replace(V, "b", V): K = InStrRev(V, "b")
    S = StrReverse(N): S = Replace(T, N, "x"): K = InStrRev(N, "a")
    S = Replace(T & "y", "a", "z", 0): K = InStrRev(T & "y", "a", 0)
  Next I
  On Error GoTo 0
  If Len(S) = 0 Then Err.Raise 6
End Sub
