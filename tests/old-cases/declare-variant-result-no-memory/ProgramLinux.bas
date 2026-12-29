Attribute VB_Name = "Program"
'Linux's version: a Declare's Variant result holding a String kind with too little memory to copy its text. Windows
'copies the OLE BSTR's text, which fails there with error 7; Linux has no OLE and no BSTR, so a String kind is error
'13 with the target kept (LANGUAGE.md, 0.0.277) and takes no memory. The program fills the memory until a copy of the
'text no longer fits (proved: a copy fails with error 7), then each try still fails with error 13 (never 7, never a
'crash), keeps the target, and a number kind after it still comes through; the next tries work the same, so nothing
'was lost. libc's memcpy, declared with only its source and length and As Variant, copies the VARIANT the program
'builds into the 24 bytes UBE provides (oleaut32's VariantCopy's place). Exit 7: every try ended that way.
Option Explicit

Private Declare Function VariantCopyV Lib "libc.so.6" Alias "memcpy" (ByVal Source As LongPtr, ByVal Bytes As LongPtr) As Variant

'Makes a text of Count characters, fills the memory in steps of 1 MB until a copy of it fails, then makes Times tries
'with a VARIANT holding the text's address; returns how many ended well: error 13 and the target kept, then a whole
'number taken. 0 when the memory could not be filled so.
Function Tries(ByVal Count As Long, ByVal Times As Long) As Long
  On Error Resume Next
  Dim B(2) As LongLong
  Dim N(2) As LongLong
  Dim Fill(0 To 63) As String
  Dim S As String
  Dim T As String
  Dim V As Variant
  Dim I As Long
  Dim Full As Boolean

  On Error Resume Next
  S = String$(Count, "x")
  If (Len(S) <> Count) Then Exit Function
  For I = 0 To 63
    Err.Clear
    T = S
    If (Err.Number = 7) Then
      Full = True
      Exit For
    End If
    T = ""
    Fill(I) = String$(524288, "f")
  Next I
  If Not Full Then Exit Function
  B(0) = 8
  B(1) = StrPtr(S)
  N(0) = 3
  N(1) = 7
  V = "kept"
  For I = 1 To Times
    Err.Clear
    V = VariantCopyV(VarPtr(B(0)), 24)
    If ((Err.Number = 13) And (V = "kept")) Then
      Err.Clear
      V = VariantCopyV(VarPtr(N(0)), 24)
      If ((Err.Number = 0) And (V = 7)) Then Tries = (Tries + 1)
    End If
    V = "kept"
  Next I
End Function

Function Main() As Long
  On Error Resume Next
  If ((Tries(6000000, 20) = 20) And (Tries(4500000, 20) = 20)) Then Main = 7
End Function
