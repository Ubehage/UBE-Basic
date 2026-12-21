Attribute VB_Name = "Program"
Option Explicit

'While a DLL call holds a record whose String array is locked and staged, the callback copies another record
'over it (B = Other): no error, the record gets the copy (VB6). 200000 rounds in 48 MB, with 200-element arrays:
'a lost stage or block fills the memory (0.0.288). Exit 1 when all rounds ran.

Private Type Box
  N As Long
  S As String
  Items() As String
End Type

Private Declare Function CallB Lib "libc.so.6" Alias "bsearch" (B As Box, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private B As Box
Private Other As Box

Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  B = Other
  Proc = 1
End Function

Function Main() As Long
  Dim I As Long
  Other.S = "other"
  For I = 1 To 200000
    ReDim B.Items(0 To 199)
    B.Items(1) = String$(5, "o")
    Call CallB(B, 0, 1, 8, AddressOf Proc)
    If (B.S <> "other") Then Exit Function
  Next I
  Main = 1
End Function
