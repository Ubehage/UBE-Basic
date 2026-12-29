Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Console.Show
  Console.WriteLine Format(Start:=2, Text:="xyz")
End Sub

Private Function Format(ByVal Text As String, ByVal Start As Long) As String
  Format = Text & CStr(Start)
End Function
