'Built-in functions and statements that succeed keep Err, with its number, Source and Description, as VB6 (owner,
'2026-12-20: "Keep Err, like VB6"): one from each library module that had a relay handler until 0.0.302, and those
'whose library routines have a handler of their own (Open, Print #, Console.ReadLine, the text comparisons; on Linux
'also Environ, Command, Format and MonthName). Then calls that fail: the program's statement gets the library's error
'with VB6's number and Description, also when Err held the same number with a description of the program's own, and
'the target keeps its value.
Option Explicit

Private Sub Seed()
  Err.Raise 1234, "Mine", "kept text"
End Sub

Private Sub Report(ByVal What As String)
  Console.WriteLine What & ": " & CStr(Err.Number) & " [" & Err.Source & "] [" & Err.Description & "]"
End Sub

Sub Main()
  Dim S As String
  Dim V As Variant
  Dim W As Variant
  Dim VA() As Variant
  Dim B As Boolean
  Dim A() As String
  Dim D As Double
  Dim N As Long
  Dim L As LongLong

  Console.Show
  On Error Resume Next
  ReDim A(0 To 1)
  A(0) = "p"
  A(1) = "q"
  ReDim VA(0 To 1)
  VA(0) = 1
  VA(1) = "x"
  Seed
  S = Environ("PATH")
  Report "Environ"
  Seed
  S = Command$()
  Report "Command"
  Seed
  V = IIf(True, 1, 2)
  Report "IIf"
  Seed
  Randomize 5
  Report "Randomize"
  Seed
  A = Split("a,b", ",")
  Report "Split"
  Seed
  A = Split("aXb", "x", -1, vbTextCompare)
  Report "Split text " & CStr(UBound(A))
  Seed
  N = InStr(1, "aXb", "x", vbTextCompare)
  Report "InStr text " & CStr(N)
  Seed
  N = InStrRev("aXb", "x", -1, vbTextCompare)
  Report "InStrRev text " & CStr(N)
  Seed
  N = StrComp("a", "A", vbTextCompare)
  Report "StrComp text " & CStr(N)
  Seed
  S = Replace("aXb", "x", "y", 1, -1, vbTextCompare)
  Report "Replace text " & S
  Seed
  S = Join(A, ",")
  Report "Join " & S
  Seed
  S = Join(A)
  Report "Join spaced " & S
  Seed
  S = Join(VA, ",")
  Report "Join Variant array " & S
  Seed
  S = Join(VA)
  Report "Join Variant array spaced " & S
  V = VA
  Seed
  S = Join(V, ",")
  Report "Join Variant " & S
  Seed
  S = Join(V)
  Report "Join Variant spaced " & S
  Seed
  S = Format$(12.5, "0.00")
  Report "Format"
  Seed
  V = CDec("1.5")
  Report "CDec"
  Seed
  B = IsNumeric("12")
  Report "IsNumeric"
  Seed
  B = IsNumeric("abc")
  Report "IsNumeric not a number " & CStr(B)
  V = 3.5
  Seed
  V = Fix(V)
  Report "Fix"
  V = CDec("2.5")
  Seed
  V = Round(V)
  Report "Round"
  Seed
  S = MonthName(3)
  Report "MonthName"
  Seed
  Console.Color 7
  Report "Console.Color"
  Seed
  Open "keeps-err.txt" For Output As #1
  Report "Open For Output"
  Seed
  Print #1, "x"; 5
  Report "Print #"
  Seed
  Close #1
  Report "Close"
  Seed
  Open "keeps-err.txt" For Append As #1
  Report "Open For Append"
  Close #1
  Seed
  Open "keeps-err.txt" For Input As #1
  Report "Open For Input"
  Seed
  Line Input #1, S
  Report "Line Input # " & S
  Seed
  B = EOF(1)
  Report "EOF"
  Seed
  L = LOF(1)
  Report "LOF"
  Close #1
  Seed
  S = Console.ReadLine()
  Report "Console.ReadLine " & S
  Err.Clear
  S = "kept"
  S = Format$(1, "0", 9)
  Report "Format fails, S " & S
  Err.Clear
  S = "kept"
  S = MonthName(13)
  Report "MonthName fails, S " & S
  Err.Clear
  V = "kept"
  V = CDec("abc")
  Report "CDec fails, V " & V
  Err.Clear
  D = 1
  D = CDbl(Split("", ",", -2)(0))
  Report "Split fails, D " & CStr(D)
  Err.Clear
  Open "no-such-file.txt" For Input As #2
  Report "Open fails"
  Err.Clear
  Print #9, "x"
  Report "Print # fails"
  Err.Clear
  S = "kept"
  S = Console.ReadLine()
  Report "Console.ReadLine fails, S " & S
  Err.Raise 5, "Mine", "kept text"
  S = "kept"
  S = MonthName(13)
  Report "MonthName fails after 5, S " & S
  Err.Raise 13, "Mine", "kept text"
  V = "kept"
  V = CDec("abc")
  Report "CDec fails after 13, V " & V
  Err.Raise 52, "Mine", "kept text"
  Print #9, "x"
  Report "Print # fails after 52"
  Err.Raise 62, "Mine", "kept text"
  S = "kept"
  S = Console.ReadLine()
  Report "Console.ReadLine fails after 62, S " & S
  Err.Raise 5, "Mine", "kept text"
  S = "kept"
  S = Mid$("abc", 0)
  Report "Mid fails after 5, S " & S
  Err.Raise 5, "Mine", "kept text"
  S = "kept"
  S = Format$(1, "0", 9)
  Report "Format fails after 5, S " & S
  Err.Raise 5, "Mine", "kept text"
  N = 7
  N = StrComp("a", "A", 2)
  Report "StrComp 2 fails after 5, N " & CStr(N)
  Err.Raise 5, "Mine", "kept text"
  V = "a"
  W = 7
  W = StrComp(V, "A", 2)
  Report "StrComp Variant 2 fails after 5, W " & CStr(W)
  Err.Raise 13, "Mine", "kept text"
  V = "x"
  W = 1
  W = V * 2
  Report "Variant times fails after 13, W " & CStr(W)
End Sub
