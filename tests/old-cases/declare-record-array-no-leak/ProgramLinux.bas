Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the record its key, the round's number its element (Base, as bsearch hands it over). Linux has no
'oleaut32, and UBE gives nothing back to a DLL there (@ube.library.destroyarray does nothing on Linux), so the
'"DLL" here builds its SAFEARRAY as SafeArrayCreate lays it out in memory of its own that it reuses each round.
'A record's dynamic array a DLL replaces by a SAFEARRAY of its own (0.0.265): the old array is freed, UBE's copy
'kept; 200000 calls with arrays of 1000 Longs in a program that may commit only 32 MB (800 MB if kept). Without a
'handler a failed statement is silent, so the handler gives 100 + I \ 10000 then.

Private Type TL
  L() As Long
End Type

Private Declare Function CallRecord Lib "libc.so.6" Alias "bsearch" (Record As TL, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

'The DLL's SAFEARRAY: 16 bytes before it (its VarType in the last 4), the header (32 bytes) and 1000 Longs.
Private Store(0 To 505) As LongLong

'Called back by bsearch while it holds the record (LParam: its address; Message: the round's number): puts in the
'record a SAFEARRAY of 1000 Longs (VT_I4, from Message), its first element Message.
Function Proc(ByVal LParam As LongPtr, ByVal Message As LongPtr) As Long
  Dim NP As LongPtr
  NP = VarPtr(Store(2))
  PokeLong (NP - 4), 3
  PokeInteger NP, 1
  PokeInteger (NP + 2), &H80
  PokeLong (NP + 4), 4
  PokeLong (NP + 8), 0
  PokeLongPtr (NP + 16), (NP + 32)
  PokeLong (NP + 24), 1000
  PokeLong (NP + 28), CLng(Message)
  PokeLong (NP + 32), CLng(Message)
  PokeLongLong LParam, NP
  Proc = 0
End Function

Function Main() As Long
  Dim R As TL, I As Long
  On Error GoTo Failed
  For I = 1 To 200000
    ReDim R.L(999)
    Call CallRecord(R, I, 1, 8, AddressOf Proc)
  Next I
  If ((LBound(R.L) = 200000) And (UBound(R.L) = 200999) And (R.L(200000) = 200000)) Then Main = 7
  Exit Function
Failed:
  Main = 100 + (I \ 10000)
End Function
