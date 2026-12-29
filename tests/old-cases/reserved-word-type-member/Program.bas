Type Handles
  Open As Long
  Print As Long
End Type
Sub Main()
  Dim H As Handles
  Console.Show
  H.Open = 6
  H.Print = 7
  Console.WriteLine CStr(H.Open) & " " & CStr(H.Print)
End Sub
