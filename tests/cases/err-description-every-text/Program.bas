'Every error number's text, through Err.Description and Error$: those with a text of their own, and the ones for a
'number below 0 and for one without a text.
Sub Main()
  Dim N As Long
  Dim Text As String
  Console.Show
  For N = -1 To 65535
    Err.Number = N
    Text = Err.Description
    Err.Clear
    If ((Text <> "Application-defined or object-defined error") Or (N = 1)) Then Console.WriteLine CStr(N) & " " & Text & "|" & Error$(N)
  Next
End Sub
