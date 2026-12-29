Option Explicit

'Format of number text beyond a Double: VB6 (measured 2026-12-16) gives the text as it is, with no error.
Sub Try(ByVal Label As String, ByVal Text As String, ByVal Style As String)
  Dim R As String
  On Error Resume Next
  R = "unset"
  If Len(Style) = 0 Then R = Format(Text) Else R = Format(Text, Style)
  Console.WriteLine Label & ": [" & R & "] err " & Err.Number
End Sub
Sub Main()
  Console.Show
  Try "plain", "1e999", ""
  Try "0.00", "1e999", "0.00"
  Try "date", "1e999", "yyyy-mm-dd"
  Try "plain308", "1e308", ""
  Try "0.00 big", "1e400", "0.00"
  Try "neg", "-1e999", "0.00"
  Try "Standard", "1e999", "Standard"
End Sub
