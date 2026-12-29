Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the record its key; the round's message is in Message. Linux has no oleaut32: the program's stand-ins
'read and make SAFEARRAYs as oleaut32 does (MakeArray for SafeArrayCreate, LockRefusal for SafeArrayRedim and
'SafeArrayDestroy, the bounds read from the header for SafeArrayGetUBound).
'A record with a dynamic array in a Declare (0.0.265): the array goes as UBE's own 64-bit SAFEARRAY, locked during
'the call; the callback reads it and writes an element; a resize or destroy is refused (locked); a SAFEARRAY it puts
'in the record is taken over (copied); one with another element size is error 13 and the old array stays; bounds
'beyond 32 bits are error 6 before the call (the callback never runs); no array: no lock, no error.

Private Type TA
  N As Long
  A() As Long
  Tail As Integer
End Type

Private Declare Function CallRecord Lib "libc.so.6" Alias "bsearch" (Record As TA, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function MemAlloc Lib "libc.so.6" Alias "calloc" (ByVal Count As LongPtr, ByVal Size As LongPtr) As LongPtr

Private Seen As String
Private Message As Long

'The element size of a VarType's elements, as SafeArrayCreate gives it.
Function SizeOf(ByVal VT As Integer) As Long
  Select Case VT
    Case 2
      SizeOf = 2
    Case 3
      SizeOf = 4
    Case 8
      SizeOf = 8
    Case 12
      SizeOf = 24
    Case 17
      SizeOf = 1
  End Select
End Function

'SafeArrayCreate's stand-in (oleaut32 is Windows'): a SAFEARRAY in the C library's memory (calloc), laid out as
'oleaut32's (LANGUAGE.md, measured 2026-12-19): the VarType in the 4 bytes before it, at 0 the dimensions, 2 the
'features (FADF_HAVEVARTYPE, with FADF_BSTR or FADF_VARIANT), 4 the element size, 8 the locks, 16 the elements'
'address, from 24 each dimension's count and lower bound, the last dimension first. B holds each dimension's count
'and lower bound, the first dimension's first, as SafeArrayCreate's bounds; the elements are 0. UBE gives a DLL's
'array nothing back on Linux (no oleaut32; @ube.library.destroyarray does nothing there), so this memory stays.
Function MakeArray(ByVal VT As Integer, ByVal Dims As Long, B() As Long) As LongPtr
  Dim Count As LongPtr, D As Long, P As LongPtr, Features As Long
  Count = 1
  For D = 0 To (Dims - 1)
    Count = (Count * B(D * 2))
  Next D
  P = (MemAlloc(1, (40 + (Dims * 8) + (Count * SizeOf(VT)))) + 16)
  Features = &H80
  If (VT = 8) Then Features = &H180
  If (VT = 12) Then Features = &H880
  PokeLong (P - 4), VT
  PokeInteger P, Dims
  PokeInteger (P + 2), Features
  PokeLong (P + 4), SizeOf(VT)
  PokeLongPtr (P + 16), (P + 24 + (Dims * 8))
  For D = 0 To (Dims - 1)
    PokeLong (P + 24 + ((Dims - 1 - D) * 8)), B(D * 2)
    PokeLong (P + 28 + ((Dims - 1 - D) * 8)), B((D * 2) + 1)
  Next D
  MakeArray = P
End Function

'oleaut32 refuses to resize or destroy a locked SAFEARRAY (DISP_E_ARRAYISLOCKED, measured 2026-12-19) and would
'resize or free an unlocked one. The stand-in for SafeArrayRedim and SafeArrayDestroy reads the same lock count:
'&H8002000D when the array is locked, 0 (oleaut32 would have gone on) when not.
Function LockRefusal(ByVal P As LongPtr) As Long
  If (PeekLong(P + 8) <> 0) Then LockRefusal = &H8002000D
End Function

'Called back by bsearch while it holds the record (LParam: its address; the array's SAFEARRAY is 8 bytes into it).
Function Proc(ByVal LParam As LongPtr, ByVal Element As LongPtr) As Long
  Dim P As LongPtr, B(1) As Long, U As Long, NP As LongPtr, D As LongPtr
  P = PeekLongPtr(LParam + 8)
  Select Case Message
    Case &H8001
      U = (PeekLong(P + 28) + PeekLong(P + 24) - 1)
      Seen = "ubound " & U & " elem " & PeekLong(PeekLongPtr(P + 16) + 8) & " redim " & Hex$(LockRefusal(P)) & " destroy " & Hex$(LockRefusal(P)) & " locks " & PeekLong(P + 8)
      PokeLong PeekLongPtr(P + 16), 99
    Case &H8002
      B(0) = 3: B(1) = 7
      NP = MakeArray(3, 1, B)
      D = PeekLongPtr(NP + 16)
      PokeLong D, 70: PokeLong D + 4, 80: PokeLong D + 8, 90
      PokeLongLong (LParam + 8), NP
    Case &H8003
      B(0) = 2: B(1) = 0
      NP = MakeArray(2, 1, B)
      PokeLongLong (LParam + 8), NP
    Case &H8004
      Seen = "called " & (P = 0)
  End Select
  Proc = 0
End Function

Sub Main()
  Dim R As TA
  Console.Show
  R.N = 5: R.Tail = 6
  ReDim R.A(1 To 4)
  R.A(3) = 33
  Message = &H8001
  Call CallRecord(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen
  Console.WriteLine "after " & R.A(1) & " " & UBound(R.A) & " " & R.N & " " & R.Tail
  ReDim Preserve R.A(1 To 6)
  Console.WriteLine "redim " & UBound(R.A)
  Message = &H8002
  Call CallRecord(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "taken " & LBound(R.A) & " " & UBound(R.A) & " " & R.A(7) & " " & R.A(8) & " " & R.A(9)
  ReDim Preserve R.A(7 To 10)
  R.A(10) = 100
  Console.WriteLine "own " & R.A(10) & " " & R.A(9)
  On Error Resume Next
  Message = &H8003
  Call CallRecord(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "mismatch " & Err.Number & " " & LBound(R.A) & " " & UBound(R.A) & " " & R.A(10)
  Err.Clear
  ReDim R.A(5000000000# To 5000000001#)
  Seen = ""
  Message = &H8004
  Call CallRecord(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "large " & Err.Number & " [" & Seen & "] " & LBound(R.A)
  Err.Clear
  Erase R.A
  Call CallRecord(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "empty " & Err.Number & " " & Seen
End Sub
