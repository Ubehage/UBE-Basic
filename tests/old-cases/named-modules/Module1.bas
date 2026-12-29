Attribute VB_Name = "Module1"
Option Explicit
Sub Main()
  Console.Show
  Console.WriteLine Module2.G(Y:=5, X:=1)
  Console.WriteLine G(X:=3)
  Module2.Store Text:="named", Count:=2
End Sub
