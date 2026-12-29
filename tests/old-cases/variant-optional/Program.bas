' Optional Variant parameters, IsMissing, and Null and Empty passed as arguments (0.0.103), as VB6 (measured
' 2026-12-11). Left out: If X with X missing, where VB6's Resume Next goes on inside the Then.
Option Explicit
Private Sub Show(ByVal Title As String, Optional X As Variant)
  Dim S As String, L As Long, W As Variant
  On Error Resume Next
  Err.Clear
  S = "IsMissing=" & IsMissing(X) & " VarType=" & VarType(X) & " TypeName=" & TypeName(X) & " IsNull=" & IsNull(X) & " IsEmpty=" & IsEmpty(X) & " IsNumeric=" & IsNumeric(X) & " IsDate=" & IsDate(X)
  Console.WriteLine Title & ": " & S & " err=" & Err.Number
  Err.Clear: S = "": S = X: Console.WriteLine "  S = X: [" & S & "] err=" & Err.Number
  Err.Clear: S = "": S = CStr(X): Console.WriteLine "  CStr: [" & S & "] err=" & Err.Number
  Err.Clear: L = -1: L = X: Console.WriteLine "  L = X: " & L & " err=" & Err.Number
  Err.Clear: W = Empty: W = X + 1: Console.WriteLine "  X + 1: VarType " & VarType(W) & " err=" & Err.Number
  Err.Clear: W = Empty: W = X & "a": Console.WriteLine "  X & a: [" & W & "] err=" & Err.Number
  Err.Clear: W = Empty: W = (X = 1): Console.WriteLine "  X = 1: VarType " & VarType(W) & " err=" & Err.Number
  Err.Clear: W = X: Console.WriteLine "  W = X: VarType " & VarType(W) & " IsMissing(W)=" & IsMissing(W) & " err=" & Err.Number
  Err.Clear: Inner X
End Sub
Private Sub Inner(Optional Y As Variant)
  Console.WriteLine "  passed on: IsMissing=" & IsMissing(Y)
End Sub
Private Sub Defaulted(Optional X As Variant = 5, Optional Y = "a")
  Console.WriteLine "Defaulted: X=" & X & " VarType " & VarType(X) & " IsMissing=" & IsMissing(X) & " Y=" & Y & " VarType " & VarType(Y) & " IsMissing=" & IsMissing(Y)
End Sub
Private Sub Untyped(Optional X)
  Console.WriteLine "Untyped: IsMissing=" & IsMissing(X) & " VarType=" & VarType(X)
End Sub
Private Sub Typed(Optional ByVal L As Long, Optional S As String)
  Console.WriteLine "Typed: IsMissing(L)=" & IsMissing(L) & " IsMissing(S)=" & IsMissing(S) & " L=" & L
End Sub
Private Sub ByValOpt(Optional ByVal X As Variant)
  Console.WriteLine "ByVal: IsMissing=" & IsMissing(X) & " VarType=" & VarType(X)
End Sub
Private Sub Changed(Optional X As Variant)
  X = 3
  Console.WriteLine "Changed: IsMissing=" & IsMissing(X) & " X=" & X
End Sub
Sub Main()
  Console.Show
  Dim V As Variant, N As Variant
  Show "missing"
  Show "given 7", 7
  N = Null: Show "given Null var", N
  Show "given Null", Null
  Show "given Empty", Empty
  Defaulted
  Defaulted 9, Null
  Untyped
  Untyped 2
  Typed
  ByValOpt
  ByValOpt 1
  Changed
  Console.WriteLine "IsNull(Null)=" & IsNull(Null) & " IsEmpty(Empty)=" & IsEmpty(Empty) & " VarType(Null)=" & VarType(Null) & " TypeName(Empty)=" & TypeName(Empty) & " IsMissing(V)=" & IsMissing(V)
End Sub
