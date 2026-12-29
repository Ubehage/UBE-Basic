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
  Dim S As String
  Dim R As String
  Dim N As Long
  Dim V As Variant
  Dim Z As Variant

  Console.Show
  Z = Null
  On Error Resume Next
  R = "": R = StrReverse("abc"): Show "rev abc", R
  R = "": R = StrReverse(""): Show "rev empty", R
  R = "": R = StrReverse("a" & ChrW(&HD83D) & ChrW(&HDE00) & "b"): Show "rev pair", (AscW(Mid$(R, 2, 1)) And 65535) & " " & (AscW(Mid$(R, 3, 1)) And 65535)
  N = -7: N = InStrRev("abcb", "b"): Show "irev 1", N
  N = -7: N = InStrRev("abcb", "b", 3): Show "irev start 3", N
  N = -7: N = InStrRev("abcb", "b", 4): Show "irev start 4", N
  N = -7: N = InStrRev("abcb", "b", 5): Show "irev start 5", N
  N = -7: N = InStrRev("abcb", "b", 0): Show "irev start 0", N
  N = -7: N = InStrRev("abcb", "b", -1): Show "irev start -1", N
  N = -7: N = InStrRev("abcb", "b", -2): Show "irev start -2", N
  N = -7: N = InStrRev("abcb", ""): Show "irev find empty", N
  N = -7: N = InStrRev("abcb", "", 2): Show "irev find empty 2", N
  N = -7: N = InStrRev("abcb", "", 9): Show "irev find empty 9", N
  N = -7: N = InStrRev("", "b"): Show "irev in empty", N
  N = -7: N = InStrRev("", ""): Show "irev both empty", N
  N = -7: N = InStrRev("abcbc", "bc"): Show "irev bc", N
  N = -7: N = InStrRev("abcbc", "bc", 4): Show "irev bc 4", N
  N = -7: N = InStrRev("aaa", "aa"): Show "irev aa", N
  N = -7: N = InStrRev("abc", "x"): Show "irev none", N
  N = -7: N = InStrRev("abcB", "b", -1, vbBinaryCompare): Show "irev binary", N
  R = "": R = Replace("abcabc", "b", "XY"): Show "rep 1", R
  R = "": R = Replace("abcabc", "b", ""): Show "rep remove", R
  R = "": R = Replace("abcabc", "", "X"): Show "rep find empty", R
  R = "": R = Replace("", "a", "X"): Show "rep empty", R
  R = "": R = Replace("abcabc", "a", "X", 3): Show "rep start 3", R
  R = "": R = Replace("abcabc", "a", "X", 7): Show "rep start 7", R
  R = "": R = Replace("abcabc", "a", "X", 8): Show "rep start 8", R
  R = "": R = Replace("abcabc", "a", "X", 0): Show "rep start 0", R
  R = "": R = Replace("abcabc", "a", "X", 1, 1): Show "rep count 1", R
  R = "": R = Replace("abcabc", "a", "X", 1, 0): Show "rep count 0", R
  R = "": R = Replace("abcabc", "a", "X", 1, -1): Show "rep count -1", R
  R = "": R = Replace("abcabc", "a", "X", 1, -2): Show "rep count -2", R
  R = "": R = Replace("aaaa", "aa", "a"): Show "rep aa", R
  R = "": R = Replace("aaa", "a", "aa"): Show "rep grow", R
  R = "": R = Replace("abcABC", "b", "x", 1, -1, vbBinaryCompare): Show "rep binary", R
  R = "": R = Replace("a.b.c", ".", ".", 2, 1): Show "rep start count", R
  V = Empty: V = StrReverse(Z): Show "rev null", VarType(V)
  V = Empty: V = InStrRev(Z, "a"): Show "irev null", VarType(V)
  V = Empty: V = InStrRev("a", Z): Show "irev null 2", VarType(V)
  V = Empty: V = Replace(Z, "a", "b"): Show "rep null", VarType(V)
  V = Empty: V = Replace("abc", Z, "b"): Show "rep null find", VarType(V)
  V = Empty: V = Replace("abc", "a", Z): Show "rep null with", VarType(V)
  V = Empty: V = InStrRev("abcb", "b"): Show "irev type", VarType(V)
  V = Empty: V = Replace("abc", "b", "x"): Show "rep type", VarType(V)
  V = Empty: V = StrReverse("abc"): Show "rev type", VarType(V)
  V = "xyz": R = "": R = StrReverse(V): Show "rev variant", R
  V = 2: N = -7: N = InStrRev("abcb", "b", V): Show "irev variant start", N
  N = -7: N = InStrRev("", "b", 0): Show "irev empty start 0", N
  N = -7: N = InStrRev("abc", "", 0): Show "irev find empty start 0", N
  N = -7: N = InStrRev("abc", "", 3): Show "irev find empty start 3", N
  N = -7: N = InStrRev("abc", "", 4): Show "irev find empty start 4", N
  N = -7: N = InStrRev("abc", "abcd"): Show "irev longer", N
  R = "": R = Replace("", "a", "X", 0): Show "rep empty start 0", R
  R = "": R = Replace("", "a", "X", 1, -2): Show "rep empty count -2", R
  R = "": R = Replace("abcabc", "", "X", 3): Show "rep find empty start 3", R
  R = "": R = Replace("abcabc", "", "X", 0): Show "rep find empty start 0", R
  R = "": R = Replace("abcabc", "a", "X", 3, 0): Show "rep count 0 start 3", R
  R = "": R = Replace("abc", "abcd", "X"): Show "rep longer", R
  R = "": R = Replace("abcabc", "a", "X", 7, -2): Show "rep start 7 count -2", R
  R = "": R = Replace$("abc", "b", "x"): Show "rep dollar", R
  R = "": R = StrReverse$("abc"): Show "rev dollar", R
  V = 12321: R = "": R = Replace(V, "2", "x"): Show "rep variant number", R
  V = 3: R = "": R = Replace("abcabc", "c", "x", V, 1): Show "rep variant start", R
  S = Replace(String$(1000000, "a"), "a", "ab")
  Show "big len", Len(S)
  Show "big remove", Len(Replace(S, "b", ""))
  Show "big irev", InStrRev(S, "b")
  Show "big irev a", InStrRev(S, "a")
  Show "big rev", Left$(StrReverse(S), 3) & " " & Len(StrReverse(S))
End Sub
