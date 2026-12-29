Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the array its key; the round's message is in Message. Linux has no oleaut32: the program's stand-ins make
'SAFEARRAYs and BSTRs as oleaut32 does (MakeArray for SafeArrayCreate, MakeDescriptor and MakeData for
'SafeArrayAllocDescriptor and SafeArrayAllocData, MakeText for SysAllocString) and count a text's units
'(TextLength for lstrlenW).
'An array of records with Strings and arrays as a parameter of a Declare (0.0.270): taken back after the call as a
'record's arrays are: a String or array the DLL put into an element becomes UBE's copy, and an array of records the
'DLL puts in the variable's place becomes UBE's.

Private Type TR
  Name As String
  V() As Long
End Type

Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (A() As TR, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function MemAlloc Lib "libc.so.6" Alias "calloc" (ByVal Count As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memmove" (ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)

Private Seen As String
Private T As String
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
  Select Case Message
    Case 1
      D = PeekLongPtr(P + 16)
      Seen = "seen " & PeekLong(P + 4) & " " & PeekLong(P + 24) & " " & TextLength(PeekLongPtr(D)) & " " & PeekLongPtr(D + 8)
      PokeLongLong D + 16, StrPtr(T)
      B(0) = 2: B(1) = 0
      NP = MakeArray(3, 1, B)
      PokeLong PeekLongPtr(NP + 16) + 4, 34
      PokeLongLong D + 8, NP
    Case 2
      NP = MakeDescriptor(1)
      PokeLong NP + 4, 16
      PokeLong NP + 24, 2
      PokeLong NP + 28, 10
      MakeData NP
      D = PeekLongPtr(NP + 16)
      PokeLongLong D, MakeText(B3): PokeLongLong D + 8, 0
      PokeLongLong D + 16, 0: PokeLongLong D + 24, 0
      PokeLongLong LParam, NP
  End Select
  Proc = 0
End Function

Sub Main()
  Dim R() As TR
  Console.Show
  T = "other": B3 = "new"
  ReDim R(1)
  R(0).Name = "abc"
  Message = 1
  Call CallR(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen
  Console.WriteLine "in place " & R(0).Name & " " & R(1).Name & " " & (StrPtr(R(1).Name) <> StrPtr(T)) & " " & UBound(R(0).V) & " " & R(0).V(1)
  R(0).V(1) = 35
  ReDim Preserve R(0).V(2)
  Console.WriteLine "own " & R(0).V(1)
  Message = 2
  Call CallR(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "replaced " & LBound(R) & " " & UBound(R) & " " & R(10).Name & " [" & R(11).Name & "]"
  R(10).Name = R(10).Name & "!"
  ReDim Preserve R(10 To 12)
  Console.WriteLine "own " & R(10).Name
End Sub
