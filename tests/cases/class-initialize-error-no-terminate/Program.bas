Option Explicit
'An object whose Class_Initialize fails is not made: no Class_Terminate for it, the variable stays Nothing (VB6).
Public InitCount As Long
Public TermCount As Long
Sub Trace(ByVal S As String)
  Console.WriteLine S
End Sub
Sub Main()
  Dim G As CI
  Console.Show
  On Error Resume Next
  Set G = New CI
  Trace "after first New: Err=" & Err.Number & " G Is Nothing=" & (G Is Nothing) & " Init=" & InitCount & " Term=" & TermCount
  Err.Clear
  Set G = New CI
  Trace "after second New: Err=" & Err.Number & " Init=" & InitCount & " Term=" & TermCount
  Set G = Nothing
  Trace "end: Init=" & InitCount & " Term=" & TermCount
End Sub
