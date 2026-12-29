Option Explicit
Sub Main()
  Dim A(2) As Long
  Dim N As Long
  Dim X As Variant
  Dim T As String
  Console.Show
  Console.WriteLine Asc%("A") & " " & AscW%("B") & " " & Val#("2.5") & " " & Sqr#(16) & " " & Int#(Exp#(0))
  Console.WriteLine Atn#(0) & " " & Cos#(0) & " " & Sin#(0) & " " & Tan#(0) & " " & Log#(1)
  Console.WriteLine InStrRev&("abcb", "b") & " " & InStr@("abc", "c") & " " & Len@("abcd") & " " & Abs%(-3)
  Console.WriteLine CInt@(2.6) & " " & CStr%(7) & " " & Int!(2.5) & " " & Fix#(-2.5) & " " & Sgn&(-9)
  Console.WriteLine StrComp#("a", "b") & " " & UBound%(A) & " " & LBound!(A) & " " & String@(2, "z")
  T = "x"
  N = FreeFile%
  X = Rnd!
  X = Timer!
  Console.WriteLine N & " " & (StrPtr&(T) <> 0) & " " & (VarPtr&(N) <> 0)
End Sub
