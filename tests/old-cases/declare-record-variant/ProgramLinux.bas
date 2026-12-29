Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the record its key; the round's message is in Message. Linux has no oleaut32: the program's stand-ins make
'SAFEARRAYs and BSTRs as oleaut32 does (MakeArray for SafeArrayCreate, MakeDescriptor and MakeData for
'SafeArrayAllocDescriptor and SafeArrayAllocData, MakeText for SysAllocString) and read the lock count as
'SafeArrayRedim does (LockRefusal).
'A record with Variants in a Declare (0.0.269): a Variant goes as its 24 bytes, as UBE holds it (its VarType at 0, a
'whole number at 8), and nothing in it is taken back after the call: the DLL's change of the number stays as it
'wrote it. A dynamic Variant array goes locked (a resize refused); one the DLL replaces or empties is error 13, and
'the program's array stays. A Variant in a record of an array the DLL hands over as its own is Empty (its bytes are
'the DLL's, here a BSTR, which UBE does not take). A String beside them is still taken.

Private Type Held
  N As Long
  V As Variant
  S As String
  F(1) As Variant
  A() As Variant
End Type

Private Type Row
  Name As String
  V As Variant
End Type

Private Type Rows
  R() As Row
End Type

Private Declare Function CallH Lib "libc.so.6" Alias "bsearch" (Record As Held, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (Record As Rows, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function MemAlloc Lib "libc.so.6" Alias "calloc" (ByVal Count As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memmove" (ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)

Private Seen As String
Private T As String
Private OffV As LongPtr, OffS As LongPtr, OffF As LongPtr, OffA As LongPtr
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

'SysAllocString's stand-in: a BSTR in the C library's memory (calloc): its length in bytes in the 4 bytes before
'the text, then the UTF-16 text and a 0. Linux's UBE copies a DLL's text up to its 0 and gives nothing back.
Function MakeText(ByVal S As String) As LongPtr
  Dim P As LongPtr
  P = (MemAlloc(1, (6 + (Len(S) * 2))) + 4)
  PokeLong (P - 4), (Len(S) * 2)
  Call CopyBytes(P, StrPtr(S), (Len(S) * 2))
  MakeText = P
End Function

'Called back by bsearch while it holds the record (LParam: its address).
Function Proc(ByVal LParam As LongPtr, ByVal Element As LongPtr) As Long
  Dim P As LongPtr, B(1) As Long
  Dim D As LongPtr
  P = PeekLongPtr(LParam + OffA)
  Select Case Message
    Case 1
      Seen = "seen " & PeekInteger(LParam + OffV) & " " & PeekLong(LParam + OffV + 8) & " " & PeekInteger(LParam + OffF + 24) & " " & PeekInteger(P) & " " & PeekLong(P + 4) & " " & Hex$(LockRefusal(P))
      PokeLong LParam + OffV + 8, 77
      PokeLongLong LParam + OffS, StrPtr(T)
    Case 2
      B(0) = 2: B(1) = 0
      PokeLongLong LParam + OffA, MakeArray(12, 1, B)
    Case 3
      PokeLongLong LParam + OffA, 0
    Case 4
      P = MakeDescriptor(1)
      PokeLong P + 4, 32
      PokeLong P + 24, 1
      PokeLong P + 28, 0
      MakeData P
      D = PeekLongPtr(P + 16)
      PokeLongLong D, MakeText(T)
      PokeInteger D + 8, 8
      PokeLongLong D + 16, MakeText(T)
      PokeLongLong D + 24, 12345
      PokeLongLong LParam, P
  End Select
  Proc = 0
End Function

Sub Main()
  Dim R As Held
  Console.Show
  OffV = VarPtr(R.V) - VarPtr(R): OffS = VarPtr(R.S) - VarPtr(R)
  OffF = VarPtr(R.F(0)) - VarPtr(R): OffA = VarPtr(R.F(1)) + 24 - VarPtr(R)
  T = "other"
  R.N = 1: R.V = 5&: R.S = "abc"
  R.F(0) = "text": R.F(1) = 2.5
  ReDim R.A(3)
  R.A(0) = "zero": R.A(3) = 3
  Message = 1
  Call CallH(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine Seen
  Console.WriteLine "after " & R.V & " " & VarType(R.V) & " " & R.S & " " & (StrPtr(R.S) <> StrPtr(T)) & " " & R.F(0) & " " & R.F(1) & " " & R.A(0) & " " & R.A(3)
  ReDim Preserve R.A(4)
  R.A(4) = "four"
  On Error Resume Next
  Message = 2
  Call CallH(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "replaced " & Err.Number & " " & UBound(R.A) & " " & R.A(0) & " " & R.A(4)
  Err.Clear
  Message = 3
  Call CallH(R, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "emptied " & Err.Number & " " & UBound(R.A) & " " & R.A(4)
  Err.Clear
  On Error GoTo 0
  Dim W As Rows
  ReDim W.R(1)
  W.R(0).V = "kept"
  Message = 4
  Call CallR(W, 0, 1, 8, AddressOf Proc)
  Console.WriteLine "rows " & UBound(W.R) & " " & W.R(0).Name & " " & VarType(W.R(0).V)
  W.R(0).V = "own"
  Console.WriteLine "own " & W.R(0).V
End Sub
