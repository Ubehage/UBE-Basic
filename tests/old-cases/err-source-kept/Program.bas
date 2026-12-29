Option Explicit

Dim Zero As Long
Dim V As Variant

'Shows what Err holds besides its description.
Sub Show(ByVal Title As String)
  Console.WriteLine Title & ": [" & Err.Number & "] [" & Err.Source & "] [" & Err.HelpFile & "] [" & Err.HelpContext & "]"
End Sub

'Raises 9 without a handler.
Sub Fails()
  Err.Raise 9
End Sub

'Raises 5 with a source and help under On Error Resume Next, and ends with Err set.
Sub WithHandler()
  On Error Resume Next
  Err.Raise 5, "InHandler", , "w.hlp", 3
End Sub

'Raises 5 with a source into its handler, which shows it and goes on with Resume Next (which clears Err).
Sub WithGoTo()
  On Error GoTo Bad
  Err.Raise 5, "GoToSrc"
  Exit Sub
Bad:
  Show "in-handler"
  Resume Next
End Sub

'How long a source and help stay: until Err.Clear, On Error, Resume, or a run-time error.
Sub Main()
  Dim X As Long
  Console.Show
  On Error Resume Next
  Err.Source = "X1"
  X = 1 / Zero
  Show "src-then-runtime"
  Err.Clear
  Err.Number = 7
  Show "clear-num7"
  Err.Source = "X2"
  On Error Resume Next
  Show "after-on-error"
  Raise1
  Raise2
  Show "empty-then-raise6"
  Err.Clear
  Fails
  Show "callee-raise"
  Err.Clear
  WithHandler
  Show "after-handler-proc"
  Err.Clear
  WithGoTo
  Show "after-goto-proc"
  Err.Clear
  Err.HelpFile = "only.hlp"
  Show "helpfile-only"
  Raise3
  Show "helpfile-then-raise"
  Err.Clear
  Raise4
  Show "ctx-zero"
  V = Null
  Raise5
  Show "null-src"
  Err.Clear
  Raise6
  X = 1 / Zero
  Show "set-then-runtime"
  Err.Clear
  Err.Source = "S2"
  Raise7
  Show "src-then-raise"
  Err.Number = 9
  Show "then-num9"
  Raise8
  Raise9
  Show "blank-then-1001"
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5, "", ""
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise2()
  Err.Raise 6
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise3()
  Err.Raise 5
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise4()
  Err.Raise 5, , , , 0
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise5()
  Err.Raise 5, V
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise6()
  Err.Raise 5, "S", "D", "H", 4
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise7()
  Err.Raise 6
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise8()
  Err.Raise 1000, "", ""
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise9()
  Err.Raise 1001
End Sub
