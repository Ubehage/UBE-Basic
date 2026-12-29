Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the record its key; the round's message is in Message. Linux has no oleaut32: the program's stand-ins make
'SAFEARRAYs and BSTRs as oleaut32 does (MakeArray for SafeArrayCreate, MakeDescriptor and MakeData for
'SafeArrayAllocDescriptor and SafeArrayAllocData, MakeText for SysAllocString), read the lock count as
'SafeArrayDestroy does (LockRefusal) and count a text's units (TextLength for lstrlenW).
'A record with a dynamic String array and an array of records with Strings and arrays in a Declare (0.0.266). Each
'array goes as a locked SAFEARRAY whose String elements are the addresses of their UTF-16 text, as a record's
'Strings are. A String element the DLL points at new text gets a copy of it (0 gives ""), the old one freed; a
'record element is taken as a record is (its Strings, its arrays). An array the DLL replaces with one of its own (a
'VT_BSTR array, an array of records made with the descriptor stand-ins) becomes UBE's copy: its texts copied, its
'arrays taken over; null empties the array; another element size is error 13 and the old array stays.

Private Type TS
  N As Long
  S() As String
End Type

Private Type TR
  Name As String
  V() As Long
End Type

Private Type TList
  Head As Long
  R() As TR
End Type

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (Record As TS, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallO Lib "libc.so.6" Alias "bsearch" (Record As TList, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function MemAlloc Lib "libc.so.6" Alias "calloc" (ByVal Count As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memmove" (ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)

Private Seen As String
Private T As String
Private B2 As String
Private B3 As String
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

'SafeArrayAllocDescriptor's stand-in: a SAFEARRAY header of Dims dimensions in the C library's memory (calloc),
'all 0, the 16 bytes before it as oleaut32 leaves room for; the caller sets the element size and bounds.
Function MakeDescriptor(ByVal Dims As Long) As LongPtr
  MakeDescriptor = (MemAlloc(1, (40 + (Dims * 8))) + 16)
  PokeInteger MakeDescriptor, Dims
End Function

'SafeArrayAllocData's stand-in: memory for the elements of the SAFEARRAY at P (its counts times its element size),
'all 0, its address put at 16.
Sub MakeData(ByVal P As LongPtr)
  Dim Count As LongPtr, D As Long
  Count = 1
  For D = 0 To (PeekInteger(P) - 1)
    Count = (Count * PeekLong(P + 24 + (D * 8)))
  Next D
  PokeLongPtr (P + 16), MemAlloc(1, (Count * PeekLong(P + 4)))
End Sub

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

'Called back by bsearch while it holds the record (LParam: its address; its array's SAFEARRAY 8 bytes into it).
Function Proc(ByVal LParam As LongPtr, ByVal Element As LongPtr) As Long
  Dim P As LongPtr, D As LongPtr, B(1) As Long, NP As LongPtr, E As LongPtr
  P = PeekLongPtr(LParam + 8)
  Select Case Message
    Case 1
      D = PeekLongPtr(P + 16)
      Seen = "texts " & TextLength(PeekLongPtr(D)) & " " & TextLength(PeekLongPtr(D + 8)) & " " & PeekLong(P + 4) & " " & Hex$(LockRefusal(P))
      PokeLongLong D, StrPtr(T)
      PokeLongLong D + 16, 0
    Case 2
      B(0) = 2: B(1) = 5
      NP = MakeArray(8, 1, B)
      D = PeekLongPtr(NP + 16)
      PokeLongLong D, MakeText(T)
      PokeLongLong D + 8, MakeText(B2)
      PokeLongLong (LParam + 8), NP
    Case 3
      PokeLongLong (LParam + 8), 0
    Case 4
      B(0) = 1: B(1) = 0
      NP = MakeArray(3, 1, B)
      PokeLongLong (LParam + 8), NP
    Case 5
      D = PeekLongPtr(P + 16)
      Seen = "records " & PeekLong(P + 4) & " " & TextLength(PeekLongPtr(D + 16)) & " " & Hex$(LockRefusal(PeekLongPtr(D + 24)))
      PokeLongLong D + 16, StrPtr(T)
      B(0) = 2: B(1) = 3
      NP = MakeArray(3, 1, B)
      PokeLong PeekLongPtr(NP + 16) + 4, 34
      PokeLongLong D + 8, NP
    Case 6
      NP = MakeDescriptor(1)
      PokeLong NP + 4, 16
      PokeLong NP + 24, 2
      PokeLong NP + 28, 10
      MakeData NP
      D = PeekLongPtr(NP + 16)
      PokeLongLong D, 0: PokeLongLong D + 8, 0
      PokeLongLong D + 16, MakeText(B3)
      B(0) = 1: B(1) = 7
      E = MakeArray(3, 1, B)
      PokeLong PeekLongPtr(E + 16), 77
      PokeLongLong D + 24, E
      PokeLongLong (LParam + 8), NP
  End Select
  Proc = 0
End Function

Sub Main()
  Dim X As TS, Y As TList, Old As LongPtr
  Console.Show
  T = "other"
  B2 = "bstr": B3 = "eleven"
  ReDim X.S(2)
  X.S(0) = "abc": X.S(1) = "defg": X.S(2) = "hi"
  Message = 1
  Call CallS(X, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen
  Console.WriteLine "after " & X.S(0) & " " & X.S(1) & " [" & X.S(2) & "] " & (StrPtr(X.S(0)) <> StrPtr(T))
  Mid$(X.S(0), 1, 1) = "O"
  Console.WriteLine "own " & X.S(0) & " " & T
  Message = 2
  Call CallS(X, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "replaced " & LBound(X.S) & " " & UBound(X.S) & " " & X.S(5) & " " & X.S(6) & " " & Len(X.S(6))
  X.S(6) = X.S(6) & "!"
  ReDim Preserve X.S(5 To 7)
  X.S(7) = "new"
  Console.WriteLine "own " & X.S(5) & " " & X.S(6) & " " & X.S(7)
  On Error Resume Next
  Message = 4
  Call CallS(X, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "mismatch " & Err.Number & " " & UBound(X.S) & " " & X.S(6)
  Err.Clear
  Message = 3
  Call CallS(X, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "emptied " & Err.Number
  Old = UBound(X.S)
  Console.WriteLine "ubound " & Err.Number
  Err.Clear
  On Error GoTo 0
  ReDim Y.R(1)
  Y.R(0).Name = "zero": Y.R(1).Name = "one"
  ReDim Y.R(1).V(4)
  Message = 5
  Call CallO(Y, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen
  Console.WriteLine "records " & Y.R(0).Name & " " & Y.R(1).Name & " " & LBound(Y.R(0).V) & " " & UBound(Y.R(0).V) & " " & Y.R(0).V(4) & " " & UBound(Y.R(1).V)
  Message = 6
  Call CallO(Y, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "replaced " & LBound(Y.R) & " " & UBound(Y.R) & " [" & Y.R(10).Name & "] " & Y.R(11).Name & " " & LBound(Y.R(11).V) & " " & Y.R(11).V(7)
  Y.R(11).Name = Y.R(11).Name & "!"
  ReDim Preserve Y.R(11).V(7 To 8)
  Console.WriteLine "own " & Y.R(11).Name & " " & UBound(Y.R(11).V) & " " & Y.R(11).V(7)
End Sub
