Private Type Holder
  V As Long
End Type

Private Function MinusOne() As Integer
  MinusOne = -1
End Function

Function Main() As Long
  Dim B As Byte
  Dim I As Integer
  Dim L As Long
  Dim LL As LongLong
  Dim T As Boolean
  Dim A(1 To 2) As Integer
  Dim H As Holder
  If (Hex$(255) <> "FF") Or (Hex(0) <> "0") Or (Hex$(4096) <> "1000") Or (Hex$(&H7FFFFFFF) <> "7FFFFFFF") Then Exit Function
  If (Hex$(9223372036854775807) <> "7FFFFFFFFFFFFFFF") Or (Hex$(171) <> "AB") Then Exit Function
  B = 200: I = -1: L = -1: LL = -1: T = True
  If (Hex$(B) <> "C8") Or (Hex$(I) <> "FFFF") Or (Hex$(L) <> "FFFFFFFF") Or (Hex$(LL) <> "FFFFFFFFFFFFFFFF") Or (Hex$(T) <> "FFFF") Then Exit Function
  I = -32768
  If (Hex$(I) <> "8000") Then Exit Function
  A(2) = -2: H.V = -16
  If (Hex$(A(2)) <> "FFFE") Or (Hex$(H.V) <> "FFFFFFF0") Or (Hex$(MinusOne()) <> "FFFF") Or (Hex(MinusOne) <> "FFFF") Then Exit Function
  I = -1
  If (Hex$(-1) <> "FFFFFFFFFFFFFFFF") Or (Hex$(I + 0) <> "FFFFFFFFFFFFFFFF") Or (Hex$(L * 1) <> "FFFFFFFFFFFFFFFF") Then Exit Function
  If (Hex$(-9223372036854775807 - 1) <> "8000000000000000") Or (Hex$(-256) <> "FFFFFFFFFFFFFF00") Then Exit Function
  If (Err.Number = 0) Then Main = 1
End Function
