Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the record its key; the round's message is in Message. memmove copies in RtlMoveMemory's place. Linux has
'no oleaut32: the program's stand-ins make SAFEARRAYs as oleaut32 does (MakeArray for SafeArrayCreate) and read the
'lock count as SafeArrayDestroy does (LockRefusal).
'Dynamic arrays deeper in a record a Declare gets (0.0.265): in a record member, in the records of a fixed array of
'them, of records without Strings or arrays, and in a record passed As Any. Each is locked during the call (the
'callback's destroy is refused) and taken over when the DLL puts a SAFEARRAY of its own there; a record copied As
'Any onto another by the DLL gives the other a copy of the array, each keeping its own.

Private Type TP
  X As Long
  Y As Long
End Type

Private Type TIn
  B() As Byte
End Type

Private Type TOut
  Head As Integer
  I(1) As TIn
  P() As TP
End Type

Private Type TL
  L() As Long
End Type

Private Declare Function CallRecord Lib "libc.so.6" Alias "bsearch" (Record As TOut, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallAny Lib "libc.so.6" Alias "bsearch" (Record As Any, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As Any, ByVal Length As LongPtr)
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

'Called back by bsearch while it holds the record (LParam: its address).
Function Proc(ByVal LParam As LongPtr, ByVal Element As LongPtr) As Long
  Dim P As LongPtr, B(3) As Long, NP As LongPtr
  Select Case Message
    Case 1
      P = PeekLongPtr(LParam + 16)
      Seen = "inner " & PeekByte(PeekLongPtr(P + 16) + 2) & " " & Hex$(LockRefusal(P))
      P = PeekLongPtr(LParam + 24)
      Seen = Seen & " points " & PeekLong(PeekLongPtr(P + 16) + 12) & " " & Hex$(LockRefusal(P)) & " " & PeekLong(P + 4)
      PokeByte PeekLongPtr(PeekLongPtr(LParam + 8) + 16), 77
    Case 2
      B(0) = 2: B(1) = 3: B(2) = 2: B(3) = 1
      NP = MakeArray(17, 2, B)
      PokeByte PeekLongPtr(NP + 16) + 1, 55
      PokeLongLong (LParam + 16), NP
    Case 3
      B(0) = 2: B(1) = 4
      NP = MakeArray(3, 1, B)
      PokeLong PeekLongPtr(NP + 16) + 4, 44
      PokeLongLong LParam, NP
  End Select
  Proc = 0
End Function

Sub Main()
  Dim R As TOut, L As TL, M As TL
  Console.Show
  ReDim R.I(0).B(5)
  ReDim R.I(1).B(1 To 3)
  R.I(1).B(3) = 9
  ReDim R.P(-1 To 1)
  R.P(0).Y = 12
  Message = 1
  Call CallRecord(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen
  Console.WriteLine "after " & R.I(0).B(0) & " " & UBound(R.I(1).B) & " " & R.P(0).Y
  Message = 2
  Call CallRecord(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "taken " & LBound(R.I(1).B, 1) & " " & UBound(R.I(1).B, 1) & " " & LBound(R.I(1).B, 2) & " " & UBound(R.I(1).B, 2) & " " & R.I(1).B(4, 1)
  R.I(1).B(4, 1) = 66
  ReDim Preserve R.I(1).B(3 To 4, 1 To 2)
  Console.WriteLine "own " & R.I(1).B(4, 1) & " " & UBound(R.I(0).B)
  Message = 3
  Call CallAny(L, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "as any " & LBound(L.L) & " " & UBound(L.L) & " " & L.L(5)
  ReDim M.L(2)
  M.L(2) = 22
  CopyMemory L, M, 8
  L.L(2) = 23
  Console.WriteLine "copied " & UBound(L.L) & " " & L.L(2) & " " & M.L(2)
End Sub
