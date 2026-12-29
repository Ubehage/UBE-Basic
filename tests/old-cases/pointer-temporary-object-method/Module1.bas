Attribute VB_Name = "Module1"
Option Explicit
Function Main() As Long
  Dim O As New Class1, V As Variant, L As Long, S As String, I As Long, C As Long
  Set V = O
  L = 41: S = "ab"
  For I = 1 To 100000
    C = C + O.Peek4(VarPtr(L + 1)) + O.Units(StrPtr(S & "cde")) + V.Peek4(VarPtr(L + 2)) + V.Units(StrPtr(S & "c"))
  Next I
  If (C = 100000 * (42 + 5 + 43 + 3)) Then Main = 1
End Function
