Private Declare Function GetStdHandle Lib "kernel32" (ByVal Which As Long) As LongPtr
Private Declare Function GetConsoleMode Lib "kernel32" (ByVal Handle As LongPtr, ByRef Mode As Long) As Long

'Returns 4 while the console takes ANSI's sequences (ENABLE_VIRTUAL_TERMINAL_PROCESSING), else 0.
Function Sequences() As Long
  Dim Mode As Long
  Call GetConsoleMode(GetStdHandle(-11), Mode)
  Sequences = (Mode And 4)
End Function

Function Main() As Long
  Dim Before As Long
  Dim During As Long
  Console.Show
  Before = Sequences()
  Console.WriteText "a"
  Console.ColorRGB QBColor(14), QBColor(1)
  During = Sequences()
  Console.WriteText "b"
  Console.Color 3
  Console.WriteText "c"
  Console.ResetColor
  Console.WriteLine "d" & CStr(Before) & CStr(During) & CStr(Sequences())
  Console.ColorRGB RGB(250, 10, 10)
  Console.WriteText "e"
  Console.ColorRGB , RGB(0, 128, 0)
  Console.WriteText "g"
  Console.Color 15, 0
  Console.WriteText "h"
  Console.ResetColor
  Console.WriteText "f"
  Main = 1
End Function
