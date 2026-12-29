Attribute VB_Name = "Module1"
Option Explicit

Private Function IsArray(ByVal Value As Long) As Boolean
  IsArray = (Value > 0)
End Function

Sub Main()
  Dim D(2) As Long
  Console.Show
  Console.WriteLine CStr(IsArray(5)) & " " & CStr(IsArray(D(1))) & " " & CStr(IsArray(Value:=-1))
End Sub
