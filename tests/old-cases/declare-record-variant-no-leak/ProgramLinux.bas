Attribute VB_Name = "Program"
Option Explicit

'A record with a String and a Variant given to a DLL that copies another such record over it (0.0.288): the DLL gets
'copies of the Strings, also the Variant's; where it changed the Variant, the place gets the DLL's value (a String
'copied, a Long as it is) and the String the Variant held is given back. 200000 rounds with 500-character Strings in
'32 MB: a lost copy or String fills the memory. Exit 1 when every round was right.

Private Type VPair
  S As String
  V As Variant
End Type

Private Declare Function CopyRec Lib "libc.so.6" Alias "memmove" (Dest As VPair, Src As VPair, ByVal Length As LongPtr) As LongPtr

Function Main() As Long
  Dim A As VPair
  Dim B As VPair
  Dim I As Long
  Dim Bad As Long
  For I = 1 To 200000
    A.S = String$(500, "s")
    A.V = String$(500, "a")
    If ((I Mod 2) = 0) Then
      B.V = CLng(I)
    Else
      B.V = String$(((I Mod 5) + 1), "b")
    End If
    B.S = "t"
    Call CopyRec(A, B, Len(A))
    If (A.S <> "t") Then Bad = (Bad + 1)
    If ((I Mod 2) = 0) Then
      If (VarType(A.V) <> vbLong) Then Bad = (Bad + 1)
      If (A.V <> I) Then Bad = (Bad + 1)
    Else
      If (A.V <> String$(((I Mod 5) + 1), "b")) Then Bad = (Bad + 1)
    End If
    If (B.S <> "t") Then Bad = (Bad + 1)
  Next I
  If (Bad = 0) Then Main = 1
End Function
