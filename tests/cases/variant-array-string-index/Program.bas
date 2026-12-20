' A String as an index of the array a Variant holds is read as a whole number (0.0.280, VB6; refused until
' then).
Option Explicit
Function Main() As Long
  Dim V As Variant, S As String
  V = Array(10, 11, 12)
  S = "1"
  Main = V(S)
End Function
