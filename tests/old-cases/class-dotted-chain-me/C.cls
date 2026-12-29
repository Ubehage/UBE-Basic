VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "C"
Option Explicit

Public Name As String
Public Other As C

Public Function Item(ByVal I As Long) As C
  Set Item = Other
End Function

Public Sub Run()
  Console.WriteLine Me.Name.Length
End Sub
