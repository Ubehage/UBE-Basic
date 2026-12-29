Option Explicit

'Shows what Err holds besides its description.
Sub Show(ByVal Title As String)
  Console.WriteLine Title & ": [" & Err.Number & "] [" & Err.Source & "] [" & Err.HelpFile & "] [" & Err.HelpContext & "]"
End Sub

'Raises 1001 without a handler, so the caller's statement fails.
Sub Inner()
  Err.Raise 1001
End Sub

'Err.Raise with each argument, Err.Source, Err.HelpFile and Err.HelpContext set and read.
Sub Main()
  Dim X As Long
  Dim Zero As Long
  Console.Show
  On Error Resume Next
  Show "start"
  X = 1 / Zero
  Show "runtime"
  Err.Clear
  Show "clear"
  Raise1
  Show "raise5"
  Raise2
  Show "raise1000"
  Raise3
  Show "raiseall"
  Raise4
  Show "raisesrc"
  Raise5
  Show "raisehelp"
  Raise6
  Show "raisectx"
  Err.Source = "Set"
  Show "setsrc"
  Err.HelpFile = "f.hlp"
  Err.HelpContext = 9
  Show "sethelp"
  Err.Number = 6
  Show "setnum"
  Inner
  Show "inner"
  Err.Clear
  Err.Source = "kept?"
  Err.Number = 7
  Show "src-then-num"
  Err.Clear
  Raise7
  Show "empty-src"
  Raise8
  Show "num-src"
  Raise9
  Show "named"
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise2()
  Err.Raise 1000
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise3()
  Err.Raise 1000, "MySrc", "MyText", "help.chm", 42
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise4()
  Err.Raise 5, "S2"
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise5()
  Err.Raise 5, , , "h.hlp"
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise6()
  Err.Raise 5, , , , 7
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise7()
  Err.Raise 5, "", ""
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise8()
  Err.Raise 5, 123
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise9()
  Err.Raise Number:=6, HelpContext:=8, Source:="named", HelpFile:="n.hlp"
End Sub
