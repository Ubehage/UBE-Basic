' The Mid statement on a Variant (0.0.106), as VB6 (measured 2026-12-12, the same lines): the Variant becomes its
' text first (VarType 8), then its characters change; Null is error 94 and stays; Empty becomes "" and then
' error 5. Fractions as text with a point (owner's rule; VB6 here "7,5").
Option Explicit
Private Type T
  V As Variant
End Type

Private Sub Report(ByVal Title As String, V As Variant)
  Console.WriteLine Title & ": err=" & Err.Number & " VarType=" & VarType(V) & " [" & V & "]"
  Err.Clear
End Sub

Sub Main()
  On Error Resume Next
  Console.Show
  Dim V As Variant, A(1) As Variant, R As T, W As Variant, D() As Variant
  V = "Hello": Mid(V, 2, 3) = "abc": Report "string", V
  V = "Hello": Mid$(V, 2, 3) = "abc": Report "string $", V
  V = 12345: Mid(V, 2, 1) = "x": Report "long 12345", V
  V = CInt(42): Mid(V, 1, 1) = "9": Report "integer 42", V
  V = 1.5: Mid(V, 1, 1) = "7": Report "double 1.5", V
  V = True: Mid(V, 1, 1) = "X": Report "boolean", V
  V = CCur(2.5): Mid(V, 1, 1) = "8": Report "currency", V
  V = Null: Mid(V, 1, 1) = "x": Report "null", V
  V = Empty: Mid(V, 1, 1) = "x": Report "empty", V
  V = "abc": Mid(V, 5) = "x": Report "start past end", V
  V = "abc": Mid(V, 0) = "x": Report "start 0", V
  V = "abc": W = "XYZW": Mid(V, 2) = W: Report "variant value", V
  V = "abc": W = 9: Mid(V, 2) = W: Report "variant number value", V
  V = "abc": W = Null: Mid(V, 2) = W: Report "variant null value", V
  A(0) = "abc": Mid(A(0), 1, 1) = "X": Report "element", A(0)
  A(1) = 123: Mid(A(1), 1, 1) = "X": Report "element number", A(1)
  R.V = "abc": Mid(R.V, 3, 1) = "Z": Report "member", R.V
  V = "abc": Mid(V, 2, 1) = "": Report "empty value", V
  V = 5: Err.Number = 11: Mid(V, 1) = "6": Report "Err kept", V
  ReDim D(0): D(0) = 7.25: Mid$(D(0), 2) = "!": Report "dynamic element", D(0)
End Sub
