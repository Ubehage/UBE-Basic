' The run-time errors of the file statements (T33 part 1), each statement alone, then Err.Number; VB6 gives
' the same numbers (measured 2026-12-15).
' Linux's version: a missing folder is written with / (\ is an ordinary character in a Linux name), and the bad
' name holds a 0 (the one character besides / that no Linux name may hold; ? is ordinary there). Lock never fails
' on Linux (LANGUAGE.md "Linux"), so "locked" gives 0.
Option Explicit
Private Sub Report(ByVal What As String)
  Console.WriteLine What & " " & CStr(Err.Number)
  Err.Clear
End Sub
Sub Main()
  Dim L As String
  Dim T As String
  Dim I As Long
  Dim N As Long
  Dim B As Boolean
  Console.Show
  On Error Resume Next
  Open "" For Output As #1
  Report "empty path"
  Open "." For Input As #1
  Report "folder input"
  Open "." For Output As #1
  Report "folder output"
  Open "missing.txt" For Input As #1
  Report "missing"
  Open "no-folder/x.txt" For Output As #1
  Report "no folder"
  Open "a" & ChrW$(0) & "b.txt" For Output As #1
  Report "bad name"
  Open "e1.txt" For Output As #0
  Report "number 0"
  Open "e1.txt" For Output As #513
  Report "number 513"
  Open "e1.txt" For Output As #512
  Report "number 512"
  Print #512, "x"
  Report "print 512"
  Close #512
  Open "e1.txt" For Output As #1
  Report "open"
  Open "e2.txt" For Output As #1
  Report "number in use"
  Open "e1.txt" For Output As #2
  Report "output twice"
  Open "e1.txt" For Input As #2
  Report "output then input"
  Line Input #1, L
  Report "line input on output"
  Print #1, "one"
  Close #1
  Open "e1.txt" For Input As #1
  Open "e1.txt" For Input As #2
  Report "input twice"
  Open "e1.txt" For Append As #3
  Report "input then append"
  Print #1, "x"
  Report "print on input"
  Line Input #1, L
  Report "line input " & L
  Line Input #1, L
  Report "past the end"
  Close
  Open "e1.txt" For Input Lock Read Write As #1
  Open "e1.txt" For Input As #2
  Report "locked"
  Close
  B = EOF(1)
  Report "eof closed"
  N = LOF(1)
  Report "lof closed"
  N = Loc(1)
  Report "loc closed"
  Print #1, "x"
  Report "print closed"
  Line Input #1, L
  Report "line input closed"
  Close #513
  Report "close 513"
  Close -1
  Report "close -1"
  Close 0, 512, 7
  Report "close 0 512 7"
  For I = 1 To 256
    N = FreeFile
    If Err.Number <> 0 Then Exit For
    Open "g" & CStr(I) & ".txt" For Output As #N
  Next I
  T = "freefile " & CStr(I) & " " & CStr(Err.Number)
  Err.Clear
  N = FreeFile(1)
  T = T & ", range 1: " & CStr(N)
  Close
  Console.WriteLine T
End Sub
