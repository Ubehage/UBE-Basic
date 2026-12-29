Attribute VB_Name = "HexUse"
Option Explicit
' Hex and Oct of what VB6 does not have or refuses, and the random numbers of threads: prints only what is
' wrong, then how many checks were made.
Private Checks As Long, Failed As Long
Private Firsts(1 To 4) As String

Private Sub Ck(ByVal What As String, ByVal Got As String, ByVal Want As String)
    Checks = Checks + 1
    If Got <> Want Then Failed = Failed + 1: Console.WriteLine What & ": " & Got & " instead of " & Want
End Sub

Private Function E() As String
    If Err.Number <> 0 Then E = " e" & Err.Number
    Err.Clear
End Function

Private Sub Start(ByVal I As Long)
    Dim k As Long, x As Single
    Firsts(I) = Rnd & " " & Rnd & " "
    If I > 2 Then Randomize
    For k = 1 To 1000 * I
        x = Rnd
    Next
    Rnd -1
    Randomize 5
    Firsts(I) = Firsts(I) & Rnd
End Sub

Sub Main(): Console.Show
    Dim q As LongLong, d As Double, c As Currency, s As String, i As Integer, l As Long, t(1 To 4) As Thread, k As Long
    On Error Resume Next
    q = -1: Ck "LongLong -1", Hex(q) & " " & Oct(q), "FFFFFFFFFFFFFFFF 1777777777777777777777"
    q = -9223372036854775807: q = q - 1: Ck "smallest", Hex(q) & " " & Oct(q), "8000000000000000 1000000000000000000000"
    q = 9223372036854775807: Ck "largest", Hex(q) & " " & Oct(q), "7FFFFFFFFFFFFFFF 777777777777777777777"
    q = 255: Ck "small LongLong", Hex(q) & " " & Oct$(q), "FF 377"
    d = 4294967296#: Ck "Double beyond Long", Hex(d) & " " & Hex(-d) & " " & Oct(d), "100000000 FFFFFFFF00000000 40000000000"
    d = 2147483648#: Ck "Double just beyond Long", Hex(d) & " " & Hex(-d) & " " & Hex(-d - 1), "80000000 80000000 FFFFFFFF7FFFFFFF"
    s = "unset": s = Hex(1E+19): Ck "beyond LongLong", s & E(), "unset e6"
    c = 922337203685477.5807@: Ck "Currency", Hex(c), "3" & "46DC5D63886" & "6"
    Ck "text", Hex("4294967296") & " " & Hex("9223372036854775807"), "100000000 7FFFFFFFFFFFFFFF"
    i = -1: l = -1: Ck "calculated", Hex(i) & " " & Hex(l) & " " & Hex(i + 0), "FFFF FFFFFFFF FFFFFFFFFFFFFFFF"
    s = "unset": s = Hex(q * 1E+300): Ck "too large", s & E(), "unset e6"
    Ck "in a text", "a" & Hex(10) & Oct(8) & "b", "aA10b"
    For k = 1 To 4
        Set t(k) = CallNew Start(k)
    Next
    For k = 1 To 4
        t(k).Wait
    Next
    For k = 1 To 4
        Ck "Rnd of thread " & k, Firsts(k), Firsts(1)
    Next
    Ck "Rnd here", Rnd & " " & Rnd & " ", Left$(Firsts(1), Len(Rnd(0) & " " & 0.7055475 & " "))
    Console.WriteLine Checks & " checks, " & Failed & " failed"
End Sub
