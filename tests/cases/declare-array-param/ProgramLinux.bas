Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the array its key; the round's message is in Message. Linux has no oleaut32: the program's stand-ins make
'SAFEARRAYs and BSTRs as oleaut32 does (MakeArray for SafeArrayCreate, MakeText for SysAllocString), read the lock
'count as SafeArrayRedim does (LockRefusal) and count a text's units (TextLength for lstrlenW).
'An array parameter of a Declare (0.0.270): the DLL gets the address of the array variable, the array locked during
'the call, taken back after it as a record's arrays are: elements changed in place stay; an array the DLL puts in
'its place becomes UBE's copy (its bounds, its texts copied); null empties it; another element size is error 13. A
'fixed array passed (a block the caller makes) cannot be replaced or emptied: error 13, the array kept. Bounds
'beyond 32 bits: error 6, no call. A Variant array the DLL replaces: error 13.

Private Declare Function CallL Lib "libc.so.6" Alias "bsearch" (A() As Long, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallV Lib "libc.so.6" Alias "bsearch" (A() As Variant, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function MemAlloc Lib "libc.so.6" Alias "calloc" (ByVal Count As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memmove" (ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)

Private Seen As String
Private T As String
Private B4 As String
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

'lstrlenW's stand-in: the UTF-16 units at P up to the first 0 (0 for a null address).
Function TextLength(ByVal P As LongPtr) As Long
  If (P = 0) Then Exit Function
  Do While (PeekInteger(P + (TextLength * 2)) <> 0)
    TextLength = (TextLength + 1)
  Loop
End Function

'SysAllocString's stand-in: a BSTR in the C library's memory (calloc): its length in bytes in the 4 bytes before
'the text, then the UTF-16 text and a 0. Linux's UBE copies a DLL's text up to its 0 and gives nothing back.
Function MakeText(ByVal S As String) As LongPtr
  Dim P As LongPtr
  P = (MemAlloc(1, (6 + (Len(S) * 2))) + 4)
  PokeLong (P - 4), (Len(S) * 2)
  Call CopyBytes(P, StrPtr(S), (Len(S) * 2))
  MakeText = P
End Function

'Called back by bsearch while it holds the array (LParam: the address of the array variable).
Function Proc(ByVal LParam As LongPtr, ByVal Element As LongPtr) As Long
  Dim P As LongPtr, D As LongPtr, B(1) As Long, NP As LongPtr
  P = PeekLongPtr(LParam)
  If (P <> 0) Then D = PeekLongPtr(P + 16)
  Select Case Message
    Case 1
      Seen = "seen " & PeekInteger(P) & " " & PeekLong(P + 4) & " " & PeekLong(P + 24) & " " & PeekLong(P + 28) & " " & PeekLong(D + 8) & " " & Hex$(LockRefusal(P))
      PokeLong D + 4, 99
    Case 2
      B(0) = 2: B(1) = 5
      NP = MakeArray(3, 1, B)
      PokeLong PeekLongPtr(NP + 16), 55
      PokeLong PeekLongPtr(NP + 16) + 4, 66
      PokeLongLong LParam, NP
    Case 3
      PokeLongLong LParam, 0
    Case 4
      B(0) = 1: B(1) = 0
      PokeLongLong LParam, MakeArray(2, 1, B)
    Case 5
      Seen = "text " & TextLength(PeekLongPtr(D)) & " " & TextLength(PeekLongPtr(D + 8))
      PokeLongLong D, StrPtr(T)
    Case 6
      B(0) = 1: B(1) = 0
      NP = MakeArray(8, 1, B)
      PokeLongLong PeekLongPtr(NP + 16), MakeText(B4)
      PokeLongLong LParam, NP
    Case 7
      B(0) = 1: B(1) = 0
      PokeLongLong LParam, MakeArray(12, 1, B)
  End Select
  Proc = 0
End Function

Sub Main()
  Dim L() As Long, F(1 To 3) As Long, S() As String, V() As Variant, I As Long
  Console.Show
  T = "other": B4 = "bstr"
  ReDim L(3)
  For I = 0 To 3: L(I) = 10 + I: Next I
  Message = 1
  Call CallL(L, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen & " " & L(1)
  Message = 2
  Call CallL(L, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "replaced " & LBound(L) & " " & UBound(L) & " " & L(5) & " " & L(6)
  L(6) = 67
  ReDim Preserve L(5 To 7)
  Console.WriteLine "own " & L(6) & " " & L(7)
  On Error Resume Next
  Message = 3
  Call CallL(L, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "emptied " & Err.Number
  I = UBound(L)
  Console.WriteLine "ubound " & Err.Number
  Err.Clear
  ReDim L(1)
  L(1) = 4
  Message = 4
  Call CallL(L, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "mismatch " & Err.Number & " " & UBound(L) & " " & L(1)
  Err.Clear
  F(1) = 1: F(2) = 2: F(3) = 3
  Message = 1
  Call CallL(F, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "fixed " & Seen & " " & F(2)
  Message = 2
  Call CallL(F, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "fixed replaced " & Err.Number & " " & LBound(F) & " " & UBound(F) & " " & F(3)
  Err.Clear
  Message = 3
  Call CallL(F, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "fixed emptied " & Err.Number & " " & UBound(F)
  Err.Clear
  ReDim L(5000000000# To 5000000001#)
  Seen = ""
  Message = 1
  Call CallL(L, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "large " & Err.Number & " [" & Seen & "] " & UBound(L)
  Err.Clear
  On Error GoTo 0
  ReDim S(1)
  S(0) = "abc": S(1) = "de"
  Message = 5
  Call CallS(S, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen & " " & S(0) & " " & S(1) & " " & (StrPtr(S(0)) <> StrPtr(T))
  Message = 6
  Call CallS(S, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "strings " & UBound(S) & " " & S(0)
  S(0) = S(0) & "!"
  Console.WriteLine "own " & S(0)
  ReDim V(1)
  V(0) = "x"
  On Error Resume Next
  Message = 7
  Call CallV(V, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "variants " & Err.Number & " " & UBound(V) & " " & V(0)
End Sub
