Attribute VB_Name = "Module1"
Option Explicit

Function Main() As Long
  Dim S As String
  S = Replace("abc", "b", "x", "2")
  If (S = "xc") Then Main = 1
End Function
