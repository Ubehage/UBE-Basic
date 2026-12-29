Attribute VB_Name = "Program"
' A field that holds a number, in the middle of a path after objects (GH.K.M.X = 2; VB6: Invalid qualifier).
' Before 0.0.290 the message said GH.K was no object.
Option Explicit
Sub Main()
  Dim GH As New Holder
  GH.K.M.X = 2
End Sub
