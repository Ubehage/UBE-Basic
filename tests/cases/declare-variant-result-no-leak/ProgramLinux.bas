Attribute VB_Name = "Program"
'Linux's version: a Declare's Variant result 1000000 times leaves no memory behind. Linux has no OLE and no BSTR, so
'a String kind in a Variant result is error 13 with the target kept (LANGUAGE.md, 0.0.277) instead of a String taken
'and a BSTR freed; libc's memcpy, declared with only its source and length and As Variant, copies the VARIANT the
'program builds into the 24 bytes UBE provides (oleaut32's VariantCopy's place). Each round: a String kind pointing at
'the program's text (error 13, the target, a String of 500 characters made new each round, kept), a whole number and
'a UI8 beyond a LongLong (a Decimal) that replace a String in the target. A String lost in any of them fills the
'32 MB. Exit 7: every result was the one expected.
Option Explicit

Private Declare Function VariantCopyV Lib "libc.so.6" Alias "memcpy" (ByVal Source As LongPtr, ByVal Bytes As LongPtr) As Variant

Function Main() As Long
  Dim B(2) As LongLong
  Dim N(2) As LongLong
  Dim D(2) As LongLong
  Dim I As Long
  Dim V As Variant
  Dim Text As String
  Dim Wrong As Long

  Text = "Hello there"
  B(0) = 8
  B(1) = StrPtr(Text)
  N(0) = 3
  N(1) = 4294967291#
  D(0) = 21
  D(1) = -1
  On Error Resume Next
  For I = 1 To 1000000
    Err.Clear
    V = String$(500, "k")
    V = VariantCopyV(VarPtr(B(0)), 24)
    If ((Err.Number <> 13) Or (Len(V) <> 500)) Then Wrong = (Wrong + 1)
    Err.Clear
    V = VariantCopyV(VarPtr(N(0)), 24)
    If ((Err.Number <> 0) Or (VarType(V) <> 3)) Then
      Wrong = (Wrong + 1)
    ElseIf (V <> -5) Then
      Wrong = (Wrong + 1)
    End If
    V = String$(500, "d")
    V = VariantCopyV(VarPtr(D(0)), 24)
    If ((Err.Number <> 0) Or (VarType(V) <> 14)) Then Wrong = (Wrong + 1)
  Next I
  If (Wrong = 0) Then Main = 7
End Function
