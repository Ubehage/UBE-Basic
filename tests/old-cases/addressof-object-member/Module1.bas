Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Dim P As LongPtr
  Dim C As New Class1
  P = AddressOf C.Run
End Sub
