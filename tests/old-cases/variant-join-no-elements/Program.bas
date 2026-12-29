' Join of an array through a Variant that has no elements yet (never dimensioned, or erased): "" and no error,
' whatever its type, as VB6 (measured 2026-12-15; UBE gave error 5 for the types Join cannot take before 0.0.189);
' with elements those stay error 5, and no array 13.
Option Explicit
Sub T(ByVal Name As String, P As Variant)
  On Error Resume Next
  Dim R As String
  R = Join(P, ",")
  Console.WriteLine Name & " [" & R & "] " & CStr(Err.Number)
End Sub
Sub Main()
  Dim E() As Integer
  Dim L() As Long
  Dim D() As Double
  Dim O() As Object
  Dim B() As Boolean
  Dim F(2) As Integer
  Dim S() As String
  Dim W() As Variant
  Dim V As Variant
  Console.Show
  T "Integer()", E
  T "Long()", L
  T "Double()", D
  T "Object()", O
  T "Boolean()", B
  T "String()", S
  T "Variant()", W
  V = E
  T "V = Integer()", V
  ReDim E(1)
  T "Integer(1)", E
  Erase E
  T "Integer() erased", E
  T "fixed Integer(2)", F
  ReDim E(1, 1)
  T "Integer(1, 1)", E
  ReDim S(1, 1)
  T "String(1, 1)", S
  V = Empty
  T "Empty", V
End Sub
