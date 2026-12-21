' Linux's version: a terminal always takes ANSI's sequences (there is no console mode to switch, which the Windows
' version checks through kernel32's GetConsoleMode), so those checks are left out. A terminal that does not say it
' shows RGB colors (COLORTERM unset, through libc's unsetenv) gets the nearest of the 16 (QBColor(14) on QBColor(1):
' 93;44, as the console's 1E; RGB(250, 10, 10): 91, as 0C); one that says so (COLORTERM=truecolor, set by the program
' through setenv, which Environ sees) gets the RGB values themselves (38;2;r;g;b and 48;2;r;g;b). A color left out
' stays, also an RGB one; Color 15, 0 sets two of the 16 again; ResetColor gives back the terminal's own colors.
Private Declare Function SetEnv Lib "libc.so.6" Alias "setenv" (ByVal Name As String, ByVal Value As String, ByVal Overwrite As Long) As Long
Private Declare Function UnsetEnv Lib "libc.so.6" Alias "unsetenv" (ByVal Name As String) As Long

Function Main() As Long
  Call UnsetEnv(StrConv("COLORTERM", vbFromUnicode))
  Console.Show
  Console.WriteText "a"
  Console.ColorRGB QBColor(14), QBColor(1)
  Console.WriteText "b"
  Console.Color 3
  Console.WriteText "c"
  Console.ResetColor
  Console.WriteLine "d"
  Console.ColorRGB RGB(250, 10, 10)
  Console.WriteText "e"
  Console.ColorRGB , RGB(0, 128, 0)
  Console.WriteText "g"
  Console.Color 15, 0
  Console.WriteText "h"
  Console.ResetColor
  Console.WriteLine "f"
  Call SetEnv(StrConv("COLORTERM", vbFromUnicode), StrConv("truecolor", vbFromUnicode), 1)
  Console.ColorRGB RGB(250, 10, 10)
  Console.WriteText "i"
  Console.ColorRGB , RGB(0, 128, 0)
  Console.WriteText "j"
  Console.Color 15, 0
  Console.WriteText "k"
  Console.ResetColor
  Console.WriteText "l"
  Main = 1
End Function
