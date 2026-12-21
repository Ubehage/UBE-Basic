Option Explicit
'Linux's version: the C library's bsearch calls the program's procedure back during the call (CallWindowProcW's
'place), the record its key, the message its element (Base, as bsearch hands it over). Linux has no oleaut32, and
'UBE gives nothing back to a DLL there (@ube.library.destroyarray does nothing on Linux), so the "DLL" here builds
'its SAFEARRAYs as SafeArrayCreate lays them out, and its BSTR as SysAllocString does, in memory of its own that it
'reuses each round (PutArray, Texts).
'A record's String array and array of records with Strings in a Declare (0.0.266): String elements the DLL points
'at other text, and arrays it replaces by VT_BSTR arrays of its own, are taken; the old Strings and arrays and the
'copies kept during the call are all freed. First 2000 calls with 10000 empty Strings (160 MB of copies if kept),
'then 40000 calls of each kind with ten 1000-character Strings, in a program that may commit only 32 MB (about 3 GB
'if kept). Without a handler a failed statement is silent, so the handler gives 100 + I \ 10000 then.

Private Type TS
  S() As String
End Type

Private Type TR
  Name As String
  V() As Long
End Type

Private Type TList
  R() As TR
End Type

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (Record As TS, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallO Lib "libc.so.6" Alias "bsearch" (Record As TList, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memmove" (ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)

Private T As String
'The DLL's memory: a BSTR of "other", a VT_BSTR array of 10, and ten VT_I4 arrays of 100.
Private Texts(0 To 3) As LongLong
Private Strings(0 To 15) As LongLong
Private Numbers(0 To 559) As LongLong

'Lays out a one-dimension SAFEARRAY as SafeArrayCreate does at the memory at Base (16 bytes before the header, its
'VarType in the last 4; the elements after the header), Count elements of VarType VT and Size bytes from 0, all 0;
'returns its address.
Function PutArray(ByVal Base As LongPtr, ByVal VT As Long, ByVal Size As Long, ByVal Count As Long) As LongPtr
  Dim P As LongPtr, K As Long
  P = (Base + 16)
  PokeLong (P - 4), VT
  PokeInteger P, 1
  If (VT = 8) Then PokeInteger (P + 2), &H180 Else PokeInteger (P + 2), &H80
  PokeLong (P + 4), Size
  PokeLong (P + 8), 0
  PokeLongPtr (P + 16), (P + 32)
  PokeLong (P + 24), Count
  PokeLong (P + 28), 0
  For K = 0 To ((Count * Size) - 1) Step 8
    PokeLongLong (P + 32 + K), 0
  Next K
  PutArray = P
End Function

'Called back by bsearch while it holds the record (LParam: its address; Message: what to do).
Function Proc(ByVal LParam As LongPtr, ByVal Message As LongPtr) As Long
  Dim D As LongPtr, NP As LongPtr, K As Long, Text As LongPtr
  D = PeekLongPtr(PeekLongPtr(LParam) + 16)
  Text = (VarPtr(Texts(0)) + 4)
  Select Case Message
    Case 1
      For K = 0 To 9
        PokeLongLong D + (K * 8), StrPtr(T)
      Next K
    Case 2
      NP = PutArray(VarPtr(Strings(0)), 8, 8, 10)
      D = PeekLongPtr(NP + 16)
      For K = 0 To 9
        PokeLongLong D + (K * 8), Text
      Next K
      PokeLongLong LParam, NP
    Case 3
      For K = 0 To 9
        PokeLongLong D + (K * 16), StrPtr(T)
        PokeLongLong D + (K * 16) + 8, PutArray(VarPtr(Numbers(K * 56)), 3, 4, 100)
      Next K
  End Select
  Proc = 0
End Function

Function Main() As Long
  Dim X As TS, Y As TList, W As TS, I As Long, K As Long
  On Error GoTo Failed
  T = "other"
  'The BSTR: its length in bytes in the 4 bytes before the text, the UTF-16 text and a 0.
  PokeLong VarPtr(Texts(0)), 10
  Call CopyBytes((VarPtr(Texts(0)) + 4), StrPtr(T), 10)
  ReDim W.S(9999)
  For I = 1 To 2000
    Call CallS(W, 4, 1, 8, AddressOf Proc)
  Next I
  For I = 1 To 40000
    ReDim X.S(9)
    For K = 0 To 9
      X.S(K) = String$(1000, "a")
    Next K
    Call CallS(X, 1 + (I Mod 2), 1, 8, AddressOf Proc)
    ReDim Y.R(9)
    For K = 0 To 9
      Y.R(K).Name = String$(1000, "b")
      ReDim Y.R(K).V(99)
    Next K
    Call CallO(Y, 3, 1, 8, AddressOf Proc)
  Next I
  If ((X.S(9) = "other") And (Y.R(9).Name = "other") And (UBound(Y.R(9).V) = 99) And (StrPtr(X.S(0)) <> StrPtr(T))) Then Main = 7
  Exit Function
Failed:
  Main = 100 + (I \ 10000)
End Function
