'A windowed program (no Console=Yes) with no standard output whose standard error goes to a file: an error no handler
'takes writes its line to that file, and no box opens.
Option Explicit

Function Main() As Long
  Dim S As String

  S = Mid$("abc", 0, 1)
  Main = 5
End Function
