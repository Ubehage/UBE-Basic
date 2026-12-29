' Windows' form of console-key-signal-terminal: ReadKey takes a key typed into a real console. (The Linux form
' checks the terminal's settings when Ctrl+C comes during ReadKey; Windows' ReadKey leaves the console's mode as
' it is, so there is nothing to give back there.)
Function Main() As Long
  Dim K As String

  Console.Show
  Console.WriteLine "press Ctrl+C, then q"
  K = Console.ReadKey()
  Console.WriteLine "key " & CStr(AscW(K))
  Main = 3
End Function
