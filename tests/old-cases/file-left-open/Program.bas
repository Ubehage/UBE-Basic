' A file the program never closes holds all it was given when the program ends, as in VB6 (measured 2026-12-15,
' T33 part 1): one written with Print #, one appended to after a first Close, one that ends without a line end.
Function Main() As Long
  Open "left.txt" For Output As #1
  Print #1, "first"
  Print #1, "second"; 2
  Open "more.txt" For Output As #2
  Print #2, "one"
  Close #2
  Open "more.txt" For Append As #2
  Print #2, "two";
End Function
