Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Dim L As Long
  Dim D As Double
  Dim S As String
  Console.Show
  On Error Resume Next
  L = 42
  D = 2.5
  Err.Raise 13
  S = "x" & L
  Console.WriteLine S & " " & CStr(Err.Number)
  S = CStr(L)
  Console.WriteLine S & " " & CStr(Err.Number)
  S = "x" & D
  Console.WriteLine S & " " & CStr(Err.Number)
End Sub
