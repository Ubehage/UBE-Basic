'Files the program left open are written out when an error ends it.
Sub Main()
  Dim Z As Long
  Open "out.txt" For Output As #1
  Print #1, "kept"
  Z = 1 \ Z
  Print #1, "not written"
End Sub
