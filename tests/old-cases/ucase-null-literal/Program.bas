' UCase of the word Null is Null, as in VB6; storing it into a String fails with error 94 and keeps the String.
Option Explicit
Sub Main()
  Dim S As String
  Console.Show
  S = "kept"
  On Error Resume Next
  S = UCase(Null)
  Console.WriteLine CStr(Err.Number) & " " & S
End Sub
