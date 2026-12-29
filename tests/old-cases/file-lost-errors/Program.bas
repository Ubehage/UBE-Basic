'The file statements' errors that are no shortage of memory: Close and FreeFile with text or Null, Spc and Tab
'with text, Print # of an object or Nothing (T38 (d)); then what the file holds. VB6's output, measured
'2026-12-17: Close closes each number as a Close of its own (under Resume Next the list's Close closes 2 after
'failing on "abc": 52, and Err keeps the 13: Close has no handler, so the last Close leaves it), and Print #
'writes the items before an object ("e", "g"), not those after it.
'The values -1 and 0 in a Variant check that Close and FreeFile, which convert twice to find a failed
'conversion, take them as VB6 does (FreeFile: any Range but 0 is 256 to 511; Close -1 is 52, Close 0 no error).
Option Explicit
Private Sub Report(ByVal What As String)
  Console.WriteLine What & " " & CStr(Err.Number)
  Err.Clear
End Sub
Private Function Contents(ByVal Path As String) As String
  Dim F As Integer
  Dim L As String
  Dim All As String
  F = FreeFile
  Open Path For Input As #F
  Do While Not EOF(F)
    Line Input #F, L
    All = All & "[" & L & "]"
  Loop
  Close #F
  Contents = All
End Function
Sub Main()
  Dim T As Thing
  Dim V As Variant
  Dim N As Integer
  Console.Show
  On Error Resume Next
  Open "m0.txt" For Output As #2
  V = "abc"
  Close #V
  Report "close text"
  V = Null
  Close #V
  Report "close null"
  V = "abc"
  Close #1, V, 2
  Report "close list"
  Print #2, "still open"
  Report "number 2 after the list"
  Close #2
  V = "abc"
  N = 5
  N = FreeFile(V)
  Report "freefile text " & CStr(N)
  V = Null
  N = 5
  N = FreeFile(V)
  Report "freefile null " & CStr(N)
  V = -1
  N = FreeFile(V)
  Report "freefile minus one " & CStr(N)
  V = 0
  N = FreeFile(V)
  Report "freefile zero " & CStr(N)
  V = -1
  Close #V
  Report "close minus one"
  V = 0
  Close #V
  Report "close zero"
  Open "m1.txt" For Output As #1
  V = "x"
  Print #1, "a"; Spc(V); "b"
  Report "spc text"
  Print #1, "c"; Tab(V); "d"
  Report "tab text"
  Set T = New Thing
  Print #1, "e"; T; "f"
  Report "print object"
  Set T = Nothing
  Print #1, "g"; T; "h"
  Report "print nothing"
  Print #1, "end"
  Close #1
  Console.WriteLine Contents("m1.txt")
End Sub
