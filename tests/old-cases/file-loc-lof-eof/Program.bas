' Loc, LOF and EOF of sequential files (T33 part 1), as VB6 gives them (measured 2026-12-15): writing, Loc is
' the bytes written since Open divided by 128, rounded down; reading, the bytes read divided by 128, rounded up,
' at least 1. EOF is True for a file opened for Output or Append.
Option Explicit
Sub Main()
  Dim I As Long
  Dim T As String
  Dim L As String
  Dim Prev As Long
  Console.Show
  Open "l.txt" For Output As #1
  T = "output: eof " & CStr(EOF(1)) & ";"
  Prev = -1
  For I = 0 To 300
    If Loc(1) <> Prev Then
      T = T & " " & CStr(I) & ":" & CStr(Loc(1)) & "/" & CStr(LOF(1))
      Prev = Loc(1)
    End If
    Print #1, "a";
  Next I
  Print #1,
  For I = 1 To 8
    Print #1, String$(60 + (I * 3), "b")
  Next I
  Console.WriteLine T
  Close #1
  Open "l.txt" For Append As #1
  Console.WriteLine "append: loc " & CStr(Loc(1)) & " lof " & CStr(LOF(1)) & " eof " & CStr(EOF(1))
  Print #1, "c"
  Console.WriteLine "append after: loc " & CStr(Loc(1)) & " lof " & CStr(LOF(1))
  Close #1
  Open "l.txt" For Input As #1
  T = "input: loc " & CStr(Loc(1)) & ";"
  Do While Not EOF(1)
    Line Input #1, L
    T = T & " " & CStr(Len(L)) & ":" & CStr(Loc(1))
  Loop
  Console.WriteLine T & "; eof " & CStr(EOF(1))
  Close #1
  Open "empty.txt" For Output As #1
  Close #1
  Open "empty.txt" For Input As #1
  Console.WriteLine "empty: loc " & CStr(Loc(1)) & " lof " & CStr(LOF(1)) & " eof " & CStr(EOF(1))
  Close #1
End Sub
