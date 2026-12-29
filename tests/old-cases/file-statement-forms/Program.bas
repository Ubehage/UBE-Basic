' The forms of the file statements (T33 part 1), as VB6 takes them (measured 2026-12-15): Access and Lock, the
' number with or without #, the path in parentheses or as a number, an expression as the number, Close with a
' list or parentheses, Print # in a one-line If, Line Input # into an element, a record's member, a With's
' member and a Variant. Line, Output, Append, Access and Binary are names too (VB6).
Option Explicit
Type Rec
  S As String
  A(2) As String
End Type
Sub Main()
  Dim Line As Long
  Dim Output As String
  Dim Append As Long
  Dim Access As Long
  Dim Binary As Long
  Dim N As Long
  Dim A(3) As String
  Dim R As Rec
  Dim T(2) As Rec
  Dim V As Variant
  Dim S As String
  Console.Show
  Line = 1
  Output = "forms1.txt"
  Append = 2
  Access = 3
  Binary = Line + Append + Access
  N = 2
  Open Output For Output Access Write Lock Read Write As Line
  Open ("forms2.txt") For Output Shared As #N + 1
  Print #Line, "one"
  Print #(N + 1), "two"
  If Binary = 6 Then Print #1, "then" Else Print #1, "else"
  If Binary = 7 Then Print #1, "then" Else Print #1, "else"
  Print #1, 5; "five"
  Close #Line, #N + 1
  Open 12 For Output Lock Write As 4
  Print #4, "named by a number"
  Close (4)
  Open "forms1.txt" For Append Access Read Write Lock Read As #5
  Print #5, "appended"
  Close
  Open "forms1.txt" For Input Access Read Shared As #1
  Line Input #1, A(1)
  Line Input #1, R.S
  Line Input #1, T(1).A(2)
  With T(2)
    Line Input #1, .S
  End With
  Line Input #1, V
  Close 1
  Console.WriteLine A(1) & "|" & R.S & "|" & T(1).A(2) & "|" & T(2).S & "|" & TypeName(V) & " " & V
  Open "forms2.txt" For Input Lock Read As #2
  Line Input #2, S
  Console.WriteLine S & " " & CStr(EOF(2))
  Close #2
  Open "12" For Input As #2
  Line Input #2, S
  Console.WriteLine S
  Close #2
End Sub
