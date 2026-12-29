Attribute VB_Name = "Module1"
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
  Dim R As String
  Dim N As Long
  Dim V As Variant
  Dim Z As Variant
  Dim D As Double

  Console.Show
  Z = Null
  On Error Resume Next
  R = "": R = Chr(65): Show "chr 65", R
  R = "": R = Chr$(97): Show "chr$ 97", R
  R = "": R = Chr(0): Show "chr 0", Len(R) & " " & AscW(R)
  R = "": R = Chr(127): Show "chr 127", AscW(R)
  R = "": R = Chr(-1): Show "chr -1", R
  R = "": R = Chr(256): Show "chr 256", AscW(R)
  R = "": R = Chr(65.5): Show "chr 65.5", R
  R = "": R = Chr(66.5): Show "chr 66.5", R
  D = 67.4: R = "": R = Chr(D): Show "chr double", R
  N = 2 ^ 31 - 1: R = "": R = Chr(N): Show "chr big", R
  V = 72: R = "": R = Chr(V): Show "chr variant", R
  V = "73": R = "": R = Chr(V): Show "chr variant text", R
  V = "x": R = "": R = Chr(V): Show "chr variant x", R
  V = Empty: V = Chr(Z): Show "chr null", VarType(V)
  V = Empty: V = Chr$(Z): Show "chr$ null", VarType(V)
  V = Empty: V = Chr(65): Show "chr type", VarType(V)
  N = -7: N = Asc("A"): Show "asc A", N
  N = -7: N = Asc("abc"): Show "asc abc", N
  N = -7: N = Asc(""): Show "asc empty", N
  N = -7: N = Asc(ChrW(32767)): Show "asc 32767", N
  N = -7: N = Asc(ChrW(9)): Show "asc tab", N
  V = Empty: V = Asc("A"): Show "asc type", VarType(V)
  V = Empty: V = Asc(Z): Show "asc null", VarType(V)
  V = "B": N = -7: N = Asc(V): Show "asc variant", N
  V = 5: N = -7: N = Asc(V): Show "asc variant number", N
  V = Empty: N = -7: N = Asc(V): Show "asc variant empty", N
  V = Empty: V = Chr(V): Show "chr empty", Len(V) & " " & VarType(V)
  R = "": R = Chr(AscW("z")): Show "chr ascw", R
  R = "": R = Chr(128): Show "unicode chr 128", AscW(R)
  R = "": R = Chr$(8364): Show "unicode chr 8364", AscW(R)
  R = "": R = Chr(65535): Show "unicode chr 65535", AscW(R)
  R = "": R = Chr(65536): Show "unicode chr 65536", R
  N = -7: N = Asc(ChrW(8364)): Show "unicode asc 8364", N
  N = -7: N = Asc(ChrW(&HFFFF)): Show "unicode asc 65535", N
End Sub
