Option Explicit
Const KB As Boolean = "0.4"

Sub Main()
  Dim B As Boolean, V As Variant
  Console.Show
  B = "0.4"
  Console.WriteLine "B " & B
  B = "0"
  Console.WriteLine "B " & B
  B = " -0.0001 "
  Console.WriteLine "B " & B
  Console.WriteLine "KB " & KB
  V = "0.4"
  B = V
  Console.WriteLine "V " & B
  Console.WriteLine "CBool " & CBool("0.4")
End Sub
