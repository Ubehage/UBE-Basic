Attribute VB_Name = "Module1"
Option Explicit

Function Main() As Long
  Dim S As String
  S = StrReverse(123)
  Main = CLng(S)
End Function
