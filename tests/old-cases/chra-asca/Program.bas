' ChrA and AscA (UBE's own; owner 2026-12-13): VB6's Chr and Asc, in Windows-1252 on every PC (0.0.137; the
' PC's code page in 0.0.136). The expected output is what VB6's Chr and Asc gave on a PC with code page 1252
' (measured 2026-12-13).
Option Explicit

Private Sub Show(ByVal Title As String, ByVal Value As String)
  If (Err.Number <> 0) Then
    Console.WriteLine Title & ": error " & Err.Number
    Err.Clear
  Else
    Console.WriteLine Title & ": [" & Value & "]"
  End If
End Sub

Sub Main()
  Dim I As Long
  Dim T As String
  Dim R As String
  Dim N As Long
  Dim V As Variant
  Dim Z As Variant

  Console.Show
  Z = Null
  For I = 128 To 255
    T = T & " " & AscW(ChrA(I))
  Next I
  Console.WriteLine "chr:" & T
  On Error Resume Next
  R = "": R = ChrA(65): Show "chra 65", R
  R = "": R = ChrA$(97): Show "chra$ 97", R
  R = "": R = ChrA(0): Show "chra 0", Len(R) & " " & AscW(R)
  R = "": R = ChrA(-1): Show "chra -1", R
  R = "": R = ChrA(256): Show "chra 256", R
  R = "": R = ChrA(Z): Show "chra null", R
  V = 66: R = "": R = ChrA(V): Show "chra variant", R
  N = -7: N = AscA(ChrW(257)): Show "asca 257", N
  N = -7: N = AscA(ChrW(8364)): Show "asca 8364", N
  N = -7: N = AscA(ChrW(945)): Show "asca 945", N
  N = -7: N = AscA(ChrW(233)): Show "asca 233", N
  N = -7: N = AscA(ChrW(129)): Show "asca 129", N
  N = -7: N = AscA(ChrW(&HD800)): Show "asca d800", N
  N = -7: N = AscA(ChrW(65533)): Show "asca 65533", N
  N = -7: N = AscA("?"): Show "asca 63", N
  N = -7: N = AscA(ChrW(8220)): Show "asca 8220", N
  N = -7: N = AscA(ChrW(12354)): Show "asca 12354", N
  N = -7: N = AscA("Abc"): Show "asca Abc", N
  N = -7: N = AscA(""): Show "asca empty", N
  N = -7: N = AscA(Z): Show "asca null", N
  V = 5: N = -7: N = AscA(V): Show "asca variant number", N
  N = 0
  For I = 0 To 255
    If (AscA(ChrA(I)) <> I) Then N = (N + 1)
  Next I
  Show "round trip misses", N
End Sub
