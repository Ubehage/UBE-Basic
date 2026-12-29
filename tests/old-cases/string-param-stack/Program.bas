Private Depth As Long

Sub Deep(ByVal S As String)
  Depth = Depth + 1
  Deep S
End Sub

Function Main() As Long
  Dim I As Long
  Dim Good As Long
  On Error Resume Next
  For I = 1 To 20
    Depth = 0
    Err.Clear
    Deep "a"
    If Err.Number = 28 And Depth > 100000 Then Good = Good + 1
  Next I
  If Good = 20 Then Main = 1
End Function
