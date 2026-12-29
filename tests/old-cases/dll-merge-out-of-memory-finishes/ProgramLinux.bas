Attribute VB_Name = "Program"
Option Explicit

'A DLL gives back two texts, and the first is too large to be taken with the memory left (0.0.288, review rev288e):
'the call fails with error 7 (Out of memory), the first place keeps what it held, and the second still gets its new
'text ("ok"). For a record of two Strings and one of two Variants (memmove copies a second record over it),
'and for an array of Strings and a Variant holding an array of Variants (the compare callback of libc's bsearch,
'standing in for the DLL, points elements 0 and 1 at texts of its own). The Linux version: 107 MB (case.txt's
'linux-program-memory-limit; the runner allows 16 MB more of address space) and texts of 35 MB and more, each
'larger than 32 MB, so that glibc's malloc gives it back to the system when it is freed and memory freed in one
'round never serves another. Measured 2026-12-21 in the Mint VM: every round is so from 104 to 136 MB of address
'space with a small locale, from 112 to 140 with glibc's locale archive loaded; the case runs in 123. Nothing
'leaks: 10 rounds of each, where one text lost would leave too little for the next.
'Exit 1 when every round was so; 3 when the large texts find no memory.

Private Type Two
  A As String
  B As String
End Type

Private Type TwoVariants
  A As Variant
  B As Variant
End Type

Private Declare Function CopyTwo Lib "libc.so.6" Alias "memmove" (Dst As Two, Src As Two, ByVal N As LongPtr) As LongPtr
Private Declare Function CopyVariants Lib "libc.so.6" Alias "memmove" (Dst As TwoVariants, Src As TwoVariants, ByVal N As LongPtr) As LongPtr
Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallV Lib "libc.so.6" Alias "bsearch" (V As Variant, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PokePtr Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr

Private Dst As Two
Private Src As Two
Private DstV As TwoVariants
Private SrcV As TwoVariants
Private Big As String
Private Small As String
Private Pad As String
Private S() As String
Private W() As Variant
Private V As Variant
Private InVariant As Boolean

'Called back by bsearch with the array (Key: the place of its SAFEARRAY, or of the Variant that holds
'it): points element 0 at the large text and element 1 at the small one, as a DLL that gives back texts of its own.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Dim Block As LongPtr
  Dim Data As LongPtr
  If InVariant Then
    Call PeekPtr(Block, (Key + 8), 8)
  Else
    Call PeekPtr(Block, Key, 8)
  End If
  Call PeekPtr(Data, (Block + 16), 8)
  If InVariant Then Data = (Data + 16)
  Call PokePtr(Data, StrPtr(Big), 8)
  If InVariant Then
    Call PokePtr((Data + 24), StrPtr(Small), 8)
  Else
    Call PokePtr((Data + 8), StrPtr(Small), 8)
  End If
  Proc = 0
End Function

Function Main() As Long
  Dim I As Long
  Dim Bad As Long
  Dim Code As Long
  Src.A = String$(17500000, "x")
  Src.B = "ok"
  For I = 1 To 10
    Dst.A = "kept" & CStr(I)
    Dst.B = "old"
    On Error Resume Next
    Call CopyTwo(Dst, Src, 16)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (Dst.A <> ("kept" & CStr(I))) Or (Dst.B <> "ok") Or (Len(Src.A) <> 17500000) Or (Src.B <> "ok") Then Bad = (Bad + 1)
  Next I
  Src.A = ""
  SrcV.A = String$(17500000, "x")
  SrcV.B = "ok"
  For I = 1 To 10
    DstV.A = "kept" & CStr(I)
    DstV.B = "old"
    On Error Resume Next
    Call CopyVariants(DstV, SrcV, 48)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (DstV.A <> ("kept" & CStr(I))) Or (DstV.B <> "ok") Or (Len(SrcV.A) <> 17500000) Or (SrcV.B <> "ok") Then Bad = (Bad + 100)
  Next I
  SrcV.A = ""
  Big = String$(25000000, "x")
  Pad = String$(23500000, "p")
  Small = "ok"
  If (Len(Big) <> 25000000) Or (Len(Pad) <> 23500000) Then
    Main = 3
    Exit Function
  End If
  For I = 1 To 10
    ReDim S(0 To 1)
    S(0) = "kept" & CStr(I)
    S(1) = "old"
    InVariant = False
    On Error Resume Next
    Call CallA(S, 0, 1, 8, AddressOf Proc)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (S(0) <> ("kept" & CStr(I))) Or (S(1) <> "ok") Then Bad = (Bad + 1000)
    ReDim W(0 To 1)
    W(0) = "kept" & CStr(I)
    W(1) = "old"
    V = W
    InVariant = True
    On Error Resume Next
    Call CallV(V, 0, 1, 8, AddressOf Proc)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (V(0) <> ("kept" & CStr(I))) Or (V(1) <> "ok") Then Bad = (Bad + 10000)
  Next I
  Main = 1
  If (Bad <> 0) Then Main = 2
End Function
