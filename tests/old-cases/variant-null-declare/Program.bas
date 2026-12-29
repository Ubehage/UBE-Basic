Option Explicit
Private Declare Function GetTickCount Lib "kernel32" (ByVal A As Long) As Long
Sub Main()
  Console.WriteLine GetTickCount(Null)
End Sub
