Attribute VB_Name = "Module1"
Option Explicit

Function Main() As Long
  Dim C As Console
  Set C = New Console
  Main = (C.Hello + (Console.Hello * 10))
End Function
