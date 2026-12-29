Option Explicit

Private Sub Note(ByVal Text As String)
  Console.WriteLine Text
End Sub

Private Sub Switch()
  On Error GoTo H
  Err.Raise 21
  Note "switch after 21 " & Err.Number
  On Error Resume Next
  Err.Raise 22
  Note "switch after 22 " & Err.Number
  On Error GoTo H
  Err.Raise 23
  Note "switch after 23 " & Err.Number
  Exit Sub
H:
  Note "handler " & Err.Number
  Resume Next
End Sub

Private Sub ResumeThenRaise()
  On Error GoTo H
  Err.Raise 31
  Note "rtr after 31 " & Err.Number
  Err.Raise 32
  Note "rtr after 32 " & Err.Number
  Exit Sub
H:
  On Error Resume Next
  Note "handler " & Err.Number
  Resume Next
End Sub

Private Sub Member()
  Dim L As Long
  On Error Resume Next
  Err.Raise 41
  Note "member " & Err.Number
  L = 1 \ L
  Note "member " & Err.Number & " " & L
End Sub

Sub Main()
  Console.Show
  On Error Resume Next
  Switch
  Note "main switch " & Err.Number
  Err.Clear
  ResumeThenRaise
  Note "main rtr " & Err.Number
  Err.Clear
  Member
End Sub
