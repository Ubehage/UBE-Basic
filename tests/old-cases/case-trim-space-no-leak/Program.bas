' UCase, LCase, Trim, LTrim, RTrim and Space (0.0.107) leave no String behind, typed or given a Variant, also
' when they fail (Null with $: error 94; Space(-1): error 5), 300000 times within 32 MB.
Option Explicit
Sub Main()
  Dim S As String, T As String, V As Variant, W As Variant, N As Variant, I As Long
  On Error Resume Next
  N = Null
  T = "  " & String$(60, "a") & "  "
  For I = 1 To 300000
    S = UCase$(T) & LCase(T): S = Trim(T) & LTrim$(T) & RTrim(T) & Space(60)
    V = T: W = UCase(V): W = LCase$(V): W = Trim(V): W = LTrim(V): W = RTrim$(V)
    V = 60: W = Space(V)
    W = UCase$(N): W = Trim$(N): W = Space(N): S = Space$(-1): W = Space(V - 61)
    W = UCase(N): W = LTrim(N)
  Next I
  On Error GoTo 0
  If Len(S) = 0 Then Err.Raise 6
End Sub
