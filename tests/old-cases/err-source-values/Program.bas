Option Explicit

Dim V As Variant
Dim D As Double
Dim Big As Double

'Shows what Err holds besides its description.
Sub Show(ByVal Title As String)
  Console.WriteLine Title & ": [" & Err.Number & "] [" & Err.Source & "] [" & Err.HelpFile & "] [" & Err.HelpContext & "]"
End Sub

'Values of other types as a source, help file and help context; numbers that do not fit; errors of the library.
Sub Main()
  Dim S As String
  Console.Show
  On Error Resume Next
  Big = 5000000000#
  Raise1
  Show "ctx-overflow"
  Err.Clear
  Err.Source = "keep"
  Err.HelpContext = Big
  Show "set-ctx-overflow"
  Err.Clear
  V = "12"
  Raise2
  Show "ctx-variant-text"
  Err.Clear
  D = 2.5
  Raise3
  Show "ctx-double"
  Err.Clear
  Err.Source = 5
  Err.HelpFile = True
  Show "set-number-texts"
  Err.Clear
  Err.Source = "custom"
  Err.HelpFile = "h"
  Err.HelpContext = 4
  S = Mid$("abc", 0)
  Show "builtin-error"
  Err.Clear
  Err.Source = "custom"
  Err.HelpContext = 4
  Err.Number = 0
  Show "number-zero"
  Err.Clear
  Raise4
  Raise5
  Show "raise-bad-number"
  Err.Clear
  Raise6
  Raise7
  Show "ctx-negative"
  V = "from variant"
  Raise8
  Show "variant-texts"
  S = Err.Source & "|" & Err.HelpFile
  Show "read-kept " & S
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise1()
  Err.Raise 5, "A", , , Big
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise2()
  Err.Raise 5, , , , V
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise3()
  Err.Raise 5, , , , D
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise4()
  Err.Raise 5, "A", , "B", 1
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise5()
  Err.Raise 70000
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise6()
  Err.Raise 5, "A", , "B", 1
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise7()
  Err.Raise 5, , , , -3
End Sub

'Raises an error for Main (Err.Raise leaves the procedure it is in).
Sub Raise8()
  Err.Raise 7, V, , V
End Sub
