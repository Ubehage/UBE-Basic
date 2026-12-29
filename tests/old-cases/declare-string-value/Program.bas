Option Explicit
Private Declare Function GetCommandLineW Lib "kernel32" () As String
Sub Main()
  Dim C As String
  Console.Show
  C = GetCommandLineW()
  Console.WriteLine CStr(Len(C) > 4) & " " & CStr(InStr(LCase$(C), ".exe") > 0)
End Sub
