Function F(ByVal A As Long, Optional ByVal S As String = "default", Optional T As String = "byref") As String
  F = A & S & T
End Function
Sub Main()
  Console.Show
  Dim Z As Long
  Dim R As String
  Dim I As Long
  On Error Resume Next
  For I = 1 To 1000
    R = F(1 \ Z)
  Next I
  Console.WriteLine Err.Number & " [" & R & "]"
  Err.Clear
  R = F(2)
  Console.WriteLine Err.Number & " [" & R & "]"
End Sub
