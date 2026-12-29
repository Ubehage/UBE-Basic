Option Explicit

'Split passes the delimiter's error up to the statement (T38, 0.0.222): a Null delimiter is error 94 (VB6),
'and A keeps its array. Before, the error stayed inside Split, which gave the whole text as one part.

Sub Main()
  Dim A() As String
  Dim D As Variant

  Console.Show
  On Error Resume Next
  A = Split("x y", " ")
  D = Null
  A = Split("a b c", D)
  Console.WriteLine "Null: " & Err.Number & " " & UBound(A) & " " & A(0)
  Err.Clear
  A = Split("a,b,c", ",")
  Console.WriteLine "after: " & Err.Number & " " & UBound(A) & " " & A(2)
End Sub
