' CBool, CByte, CLngLng and CVar (0.0.138) leave no String or Variant behind, given text or Variants, also when
' they fail (errors 13, 6 and 94), 300000 times within 32 MB.
Option Explicit
Sub Main()
  Dim S As String, V As Variant, W As Variant, N As Variant, I As Long, F As Boolean, B As Byte, L As LongLong
  On Error Resume Next
  N = Null
  For I = 1 To 300000
    S = String$(40, " ") & "1"
    F = CBool(S & " ") : B = CByte(S) : L = CLngLng(S & "0")
    F = CBool("x" & S) : B = CByte(S & "000") : L = CLngLng(N)
    V = S & "2": F = CBool(V): B = CByte(V): L = CLngLng(V)
    W = CVar(S & "3"): W = CVar(V): W = CVar(N): W = CVar(I)
    F = CBool(" true" & Space$(30))
  Next I
  On Error GoTo 0
  If (L <> 12) Or (W <> 300000) Then Err.Raise 6
End Sub
