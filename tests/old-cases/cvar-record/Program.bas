' CVar of a record: a record cannot be a Variant. (0.0.138)
Option Explicit
Private Type Rec
  N As Long
End Type
Sub Main()
  Dim F As Boolean, B As Byte, L As LongLong, V As Variant, A(1 To 2) As Long, R As Rec, O As Object
  V = CVar(R)
End Sub
