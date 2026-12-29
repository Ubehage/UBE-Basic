Attribute VB_Name = "Program"
Option Explicit

'A DLL gives back two texts, and the first is too large to be taken with the memory left (0.0.288, review rev288e):
'the call fails with error 7 (Out of memory), the first place keeps what it held, and the second still gets its new
'text ("ok"). For a record of two Strings and one of two Variants (RtlMoveMemory copies a second record over it),
'and for an array of Strings and a Variant holding an array of Variants (the callback of CallWindowProcW, standing
'in for the DLL, points elements 0 and 1 at texts of its own). Nothing leaks: 30 rounds of each in 64 MB with texts
'of 20 MB and more. Exit 1 when every round was so.

Private Type Two
  A As String
  B As String
End Type

Private Type TwoVariants
  A As Variant
  B As Variant
End Type

Private Declare Sub CopyTwo Lib "kernel32" Alias "RtlMoveMemory" (Dst As Two, Src As Two, ByVal N As LongPtr)
Private Declare Sub CopyVariants Lib "kernel32" Alias "RtlMoveMemory" (Dst As TwoVariants, Src As TwoVariants, ByVal N As LongPtr)
Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, A() As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallV Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, V As Variant, ByVal W As LongPtr) As LongPtr
Private Declare Sub PokePtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr)
Private Declare Sub PeekPtr Lib "kernel32" Alias "RtlMoveMemory" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr)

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

'Called back by CallWindowProcW with the array (WParam: the place of its SAFEARRAY, or of the Variant that holds
'it): points element 0 at the large text and element 1 at the small one, as a DLL that gives back texts of its own.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim Block As LongPtr
  Dim Data As LongPtr
  If InVariant Then
    Call PeekPtr(Block, (WParam + 8), 8)
  Else
    Call PeekPtr(Block, WParam, 8)
  End If
  Call PeekPtr(Data, (Block + 16), 8)
  If InVariant Then Data = (Data + 16)
  Call PokePtr(Data, StrPtr(Big), 8)
  If InVariant Then
    Call PokePtr((Data + 24), StrPtr(Small), 8)
  Else
    Call PokePtr((Data + 8), StrPtr(Small), 8)
  End If
  Proc = 1
End Function

Function Main() As Long
  Dim I As Long
  Dim Bad As Long
  Dim Code As Long
  Src.A = String$(10000000, "x")
  Src.B = "ok"
  For I = 1 To 30
    Dst.A = "kept" & CStr(I)
    Dst.B = "old"
    On Error Resume Next
    Call CopyTwo(Dst, Src, 16)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (Dst.A <> ("kept" & CStr(I))) Or (Dst.B <> "ok") Or (Len(Src.A) <> 10000000) Or (Src.B <> "ok") Then Bad = (Bad + 1)
  Next I
  Src.A = ""
  SrcV.A = String$(10000000, "x")
  SrcV.B = "ok"
  For I = 1 To 30
    DstV.A = "kept" & CStr(I)
    DstV.B = "old"
    On Error Resume Next
    Call CopyVariants(DstV, SrcV, 48)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (DstV.A <> ("kept" & CStr(I))) Or (DstV.B <> "ok") Or (Len(SrcV.A) <> 10000000) Or (SrcV.B <> "ok") Then Bad = (Bad + 100)
  Next I
  SrcV.A = ""
  Big = String$(12000000, "x")
  Pad = String$(15000000, "p")
  Small = "ok"
  For I = 1 To 30
    ReDim S(0 To 1)
    S(0) = "kept" & CStr(I)
    S(1) = "old"
    InVariant = False
    On Error Resume Next
    Call CallA(AddressOf Proc, 0, 1, S, 0)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (S(0) <> ("kept" & CStr(I))) Or (S(1) <> "ok") Then Bad = (Bad + 1000)
    ReDim W(0 To 1)
    W(0) = "kept" & CStr(I)
    W(1) = "old"
    V = W
    InVariant = True
    On Error Resume Next
    Call CallV(AddressOf Proc, 0, 1, V, 0)
    Code = Err.Number
    On Error GoTo 0
    If (Code <> 7) Or (V(0) <> ("kept" & CStr(I))) Or (V(1) <> "ok") Then Bad = (Bad + 10000)
  Next I
  Main = 1
  If (Bad <> 0) Then Main = 2
End Function
