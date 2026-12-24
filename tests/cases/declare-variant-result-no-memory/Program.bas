Attribute VB_Name = "Program"
'A Declare's Variant result holding a large OLE BSTR, with too little memory to take its text (0.0.277): the
'statement fails with error 7 and its target keeps its value, and the BSTR is freed once. VariantCopy copies the
'program's BSTR, so a try needs the BSTR twice and the text once. Exit 7: every try ended well.
'The text goes by StrPtr: as a ByVal String the DLL would get a copy of the call's own (twice its size; 0.0.288).
Option Explicit

Private Declare Function VariantCopyV Lib "oleaut32" Alias "VariantCopy" (ByVal Source As LongPtr) As Variant
Private Declare Function SysAllocStringLen Lib "oleaut32" (ByVal Text As LongPtr, ByVal Count As Long) As LongPtr
Private Declare Sub SysFreeString Lib "oleaut32" (ByVal Text As LongPtr)

'Makes Times copies of a VARIANT holding a BSTR of Count characters; returns how many ended well: with error 7 and
'the target kept, or (MayFit) with the text whole.
Function Tries(ByVal Count As Long, ByVal Times As Long, ByVal MayFit As Boolean) As Long
  On Error Resume Next
  Dim B(2) As LongLong
  Dim S As String
  Dim V As Variant
  Dim I As Long

  S = String$(Count, "x")
  B(0) = 8
  B(1) = SysAllocStringLen(StrPtr(S), Count)
  S = ""
  If (B(1) = 0) Then Exit Function
  For I = 1 To Times
    Err.Clear
    V = "kept"
    V = VariantCopyV(VarPtr(B(0)))
    If (Err.Number = 7) Then
      If (V = "kept") Then Tries = (Tries + 1)
    ElseIf ((Err.Number = 0) And MayFit) Then
      If (Len(V) = Count) Then Tries = (Tries + 1)
    End If
  Next I
  V = Empty
  SysFreeString B(1)
End Function

Function Main() As Long
  On Error Resume Next
  If ((Tries(6000000, 20, False) = 20) And (Tries(4500000, 20, True) = 20)) Then Main = 7
End Function
