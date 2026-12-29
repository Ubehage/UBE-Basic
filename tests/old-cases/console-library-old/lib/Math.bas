Attribute VB_Name = "Math"
'VB6's functions on numbers (VBA.Math), as UBE library code. So far for whole numbers only.
Option Explicit

'Returns a number without its sign (VB6: Abs). The smallest LongLong has no positive counterpart: error 6
'(Overflow), raised so the caller's statement fails.
Public Function Abs(ByVal Number As LongLong) As LongLong
  If (Number >= 0) Then
    Abs = Number
  ElseIf (Number = (-9223372036854775807 - 1)) Then
    Err.Raise 6
  Else
    Abs = -Number
  End If
End Function

'Returns the sign of a number: -1, 0 or 1 (VB6: Sgn, an Integer).
Public Function Sgn(ByVal Number As LongLong) As Integer
  If (Number > 0) Then
    Sgn = 1
  ElseIf (Number < 0) Then
    Sgn = -1
  End If
End Function
