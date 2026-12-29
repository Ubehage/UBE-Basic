' CLngLng of an object: an object is no number. (0.0.138)
Option Explicit
Private Type Rec
  N As Long
End Type
Sub Main()
  Dim F As Boolean, B As Byte, L As LongLong, V As Variant, A(1 To 2) As Long, R As Rec, O As Object
  L = CLngLng(O)
End Sub
