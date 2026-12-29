Option Explicit
'Linux's version: Linux has no oleaut32, so the program reads the SAFEARRAY part of UBE's array block itself, as
'oleaut32 reads it on Windows (LANGUAGE.md, measured 2026-12-19: at 0 the dimensions (2 bytes), 4 the element
'size, 8 the locks, 16 the elements' address, from 24 each dimension's count and lower bound, the last dimension
'first). Stand-ins: Shape for SafeArrayGetDim, GetElemsize, GetLBound and GetUBound; PtrOfIndex for
'SafeArrayPtrOfIndex (the first dimension's index first; outside the bounds DISP_E_BADINDEX, as oleaut32);
'LockArray and UnlockArray add and take one from the lock count, as SafeArrayLock and SafeArrayUnlock do.
'The same arrays as on Windows: a dynamic array (in a record, so the program can reach its block), a Variant's
'array (Array), bytes made from a String and Split's array. A lock put on the array is UBE's lock: ReDim then
'gives error 10. Bounds that do not fit 32 bits stay UBE's own.

Private Type Holder
  A() As Long
End Type

Private Type ByteHolder
  B() As Byte
End Type

Private Type TextHolder
  T() As String
End Type

'The count and lower bound of dimension D (1 the first) of the SAFEARRAY at P: the last dimension comes first.
Function CountOf(ByVal P As LongPtr, ByVal D As Long) As Long
  CountOf = PeekLong(P + 24 + ((PeekInteger(P) - D) * 8))
End Function

Function LowOf(ByVal P As LongPtr, ByVal D As Long) As Long
  LowOf = PeekLong(P + 28 + ((PeekInteger(P) - D) * 8))
End Function

Function Shape(ByVal P As LongPtr) As String
  Dim D As Long
  Shape = "dims " & PeekInteger(P) & " size " & PeekLong(P + 4)
  For D = 1 To PeekInteger(P)
    Shape = Shape & " (" & LowOf(P, D) & " To " & (LowOf(P, D) + CountOf(P, D) - 1) & ")"
  Next D
End Function

'SafeArrayPtrOfIndex's work: the address of the element at the indexes in I (the first dimension's first);
'returns 0, or DISP_E_BADINDEX for an index outside its dimension's bounds.
Function PtrOfIndex(ByVal P As LongPtr, I() As Long, Address As LongPtr) As Long
  Dim D As Long, Offset As LongPtr, Step As LongPtr, K As Long
  Step = 1
  For D = 1 To PeekInteger(P)
    K = I(D - 1) - LowOf(P, D)
    If ((K < 0) Or (K >= CountOf(P, D))) Then
      PtrOfIndex = &H8002000B
      Exit Function
    End If
    Offset = Offset + (K * Step)
    Step = Step * CountOf(P, D)
  Next D
  Address = PeekLongPtr(P + 16) + (Offset * PeekLong(P + 4))
  PtrOfIndex = 0
End Function

Sub LockArray(ByVal P As LongPtr)
  PokeLong P + 8, PeekLong(P + 8) + 1
End Sub

Sub UnlockArray(ByVal P As LongPtr)
  PokeLong P + 8, PeekLong(P + 8) - 1
End Sub

Sub Main()
  Dim H As Holder, BH As ByteHolder, TH As TextHolder, P As LongPtr, V As Variant
  Dim I(1) As Long, Address As LongPtr, R As Long
  Console.Show
  ReDim H.A(-2 To 3, 5 To 10)
  P = PeekLongPtr(VarPtr(H))
  Console.WriteLine "two " & Shape(P)
  I(0) = 1: I(1) = 7
  R = PtrOfIndex(P, I, Address)
  Console.WriteLine "element " & R & " " & (Address = VarPtr(H.A(1, 7)))
  ReDim Preserve H.A(-2 To 3, 5 To 20)
  P = PeekLongPtr(VarPtr(H))
  Console.WriteLine "preserve " & Shape(P)
  LockArray P
  On Error Resume Next
  ReDim H.A(1 To 2, 1 To 2)
  Console.WriteLine "locked " & Err.Number & " " & UBound(H.A, 2)
  Err.Clear
  On Error GoTo 0
  UnlockArray P
  ReDim H.A(1 To 2, 1 To 2)
  Console.WriteLine "unlocked " & UBound(H.A, 2)
  V = Array(10, 20, 30)
  Console.WriteLine "variant " & Shape(PeekLongPtr(VarPtr(V) + 8))
  BH.B = "abc"
  Console.WriteLine "bytes " & Shape(PeekLongPtr(VarPtr(BH)))
  TH.T = Split("a,b,c,d", ",")
  Console.WriteLine "split " & Shape(PeekLongPtr(VarPtr(TH)))
  ReDim H.A(5000000000# To 5000000002#)
  Console.WriteLine "large " & LBound(H.A) & " " & UBound(H.A)
  Erase H.A
  Console.WriteLine "erased " & (PeekLongPtr(VarPtr(H)) = 0)
End Sub
