'The program's error keeps its number, source, description, help file and help context across library procedures that
'succeed or recover: Split with a text comparison (a handler, no error), a Double beyond a Decimal compared with a
'Decimal (DoubleDigits recovers from a real error 6), InStr with a text comparison, CStr, Format$ and Join.
Option Explicit

'Writes what Err holds after Title's call.
Private Sub Show(ByVal Title As String)
  Console.WriteLine Title & ": " & CStr(Err.Number) & " [" & Err.Source & "] [" & Err.Description & "] [" & Err.HelpFile & "] " & CStr(Err.HelpContext)
End Sub

Sub Main()
  Dim Parts() As String
  Dim A As Variant
  Dim B As Variant
  Dim S As String
  Dim P As Long

  Console.Show
  On Error Resume Next
  Err.Raise 1234, "MySrc", "MyDesc", "MyHelp", 77
  Parts = Split("aXbxc", "x", -1, vbTextCompare)
  Show "Split " & CStr(UBound(Parts))
  A = 1E+29
  B = CDec(1)
  Err.Raise 1234, "MySrc", "MyDesc", "MyHelp", 77
  P = (A = B)
  Show "compare " & CStr(P)
  Err.Raise 1234, "MySrc", "MyDesc", "MyHelp", 77
  P = InStr(1, "abcSS", "ss", vbTextCompare)
  Show "InStr " & CStr(P)
  Err.Raise 1234, "MySrc", "MyDesc", "MyHelp", 77
  S = CStr(15)
  Show "CStr " & S
  Err.Raise 1234, "MySrc", "MyDesc", "MyHelp", 77
  S = Format$(12, "000")
  Show "Format " & S
  Err.Raise 1234, "MySrc", "MyDesc", "MyHelp", 77
  S = Join(Parts, "-")
  Show "Join " & S
End Sub
