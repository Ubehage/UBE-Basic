Attribute VB_Name = "Module2"
Option Explicit

Sub Show()
  Console.WriteLine "other " & TypeName(Kid)
  Console.WriteLine "module " & TypeName(Module1.Kid)
End Sub
