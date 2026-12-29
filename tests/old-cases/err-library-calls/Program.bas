Option Explicit

'A library procedure the program calls that uses a handler (On Error) clears Err, number and description, also
'when it succeeds, as the program's own procedures do: Environ, Command, Format (since 0.0.224), Open,
'Print # (since 0.0.226), Randomize, Fix of a Variant, Console.ReadLine and Console.Color (owner,
'2026-12-16: "If usercode calls a function while it still has not read the previous error, that is their own
'problem"; VB6 keeps Err for all of them, measured 2026-12-16). One without a handler leaves Err as it was
'(Close and FreeFile, which check their numbers without one since 0.0.226; TypeName, CVar and Array, which
'check their results, since 0.0.227; Line Input #), and so do operators and conversions, where the program writes no call (Variant +, CStr).

Sub SetErr()
  Err.Number = 1000
  Err.Description = "outer text"
End Sub

Sub Show(ByVal What As String)
  Console.WriteLine What & ": " & Err.Number & " " & Err.Description
End Sub

Sub Main()
  Dim S As String
  Dim V As Variant
  Console.Show
  On Error Resume Next
  SetErr
  S = Environ("PATH")
  Show "Environ name"
  SetErr
  S = Environ(1)
  Show "Environ number"
  SetErr
  S = Command$()
  Show "Command"
  SetErr
  S = Format(1.5, "0.00")
  Show "Format"
  SetErr
  Open "errkept.txt" For Output As #1
  Show "Open"
  SetErr
  Print #1, "line"
  Show "Print"
  SetErr
  Close #1
  Show "Close"
  SetErr
  V = 1
  S = FreeFile(V)
  Show "FreeFile"
  Open "errkept.txt" For Input As #1
  SetErr
  Line Input #1, S
  Show "Line Input " & S
  Close #1
  SetErr
  Randomize 5
  Show "Randomize"
  SetErr
  V = 2.5
  V = Fix(V)
  Show "Fix"
  SetErr
  V = V + 1
  Show "Variant +"
  SetErr
  S = TypeName(V)
  Show "TypeName"
  SetErr
  S = CStr(V)
  Show "CStr"
  SetErr
  V = CVar(S)
  Show "CVar"
  SetErr
  V = Array(1, "a")
  Show "Array"
  SetErr
  S = TypeName(V)
  Show "TypeName " & S
  SetErr
  S = Console.ReadLine()
  Show "ReadLine " & S
  SetErr
  Console.Color 14, 1
  Show "Color"
End Sub
