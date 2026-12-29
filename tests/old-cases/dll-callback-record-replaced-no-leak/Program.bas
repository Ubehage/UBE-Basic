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

Private Declare Function CallB Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, B As Box, ByVal W As LongPtr) As LongPtr

Private B As Box
Private Other As Box

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  B = Other
  Proc = 1
End Function

Function Main() As Long
  Dim I As Long
  Other.S = "other"
  For I = 1 To 200000
    ReDim B.Items(0 To 199)
    B.Items(1) = String$(5, "o")
    Call CallB(AddressOf Proc, 0, 1, B, 0)
    If (B.S <> "other") Then Exit Function
  Next I
  Main = 1
End Function
