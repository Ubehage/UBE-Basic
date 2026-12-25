'A Decimal compared with a Double beyond a Decimal (1E+31) is True and keeps Err, with and without the program's
'On Error Resume Next. The library's DoubleDigits reaches its handler label by GoTo without an error and reads Err.
Option Explicit

Private Sub Compare(ByVal Title As String)
  Dim A As Variant
  Dim B As Variant
  A = CDec(1)
  B = 1E+31
  Console.WriteLine Title & " no Err: " & CStr(A < B) & " Err=" & CStr(Err.Number)
  Err.Number = 5
  Console.WriteLine Title & " Err 5: " & CStr(A < B) & " Err=" & CStr(Err.Number)
  Err.Number = 6
  Console.WriteLine Title & " Err 6: " & CStr(A < B) & " Err=" & CStr(Err.Number)
  Err.Number = 0
End Sub

Private Sub CompareResumeNext()
  On Error Resume Next
  Compare "resume next"
End Sub

'A Double beyond a Decimal compared for equality with a Decimal (1E+29 = CDec(1)): DoubleDigits gets a real error 6 and
'recovers. The program's error keeps its number, source, description, help file and help context.
Private Sub CompareTexts()
  Dim A As Variant
  Dim B As Variant
  On Error Resume Next
  A = 1E+29
  B = CDec(1)
  Err.Raise 1234, "MySrc", "MyDesc", "MyHelp", 77
  Console.WriteLine "texts: " & CStr(A = B) & " " & CStr(Err.Number) & " [" & Err.Source & "] [" & Err.Description & "] [" & Err.HelpFile & "] " & CStr(Err.HelpContext)
  Err.Clear
  Console.WriteLine "texts no Err: " & CStr(A = B) & " " & CStr(Err.Number) & " [" & Err.Source & "] [" & Err.Description & "]"
End Sub

Sub Main()
  Console.Show
  Compare "plain"
  CompareResumeNext
  CompareTexts
End Sub
