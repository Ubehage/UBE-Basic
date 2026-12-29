' Chr, ChrA, Asc and AscA (0.0.136) leave no String behind, typed or given a Variant, also when they fail
' (Null: error 94; 70000 or -1: error 5), 300000 times within 32 MB.
Option Explicit
Sub Main()
  Dim S As String, V As Variant, N As Variant, I As Long, K As Long
  On Error Resume Next
  N = Null
  For I = 1 To 300000
    S = Chr(I Mod 65536) & ChrA$(I Mod 256) & Chr$(65): K = Asc(S & "x") + AscA("y" & S)
    V = 200: S = Chr(V) & ChrA(V): V = "z": K = Asc(V) + AscA(V)
    S = Chr(N): S = ChrA(N): K = Asc(N): K = AscA(N): S = Chr(70000): S = ChrA(-1): K = AscA("")
  Next I
  On Error GoTo 0
  If Len(S) = 0 Then Err.Raise 6
End Sub
