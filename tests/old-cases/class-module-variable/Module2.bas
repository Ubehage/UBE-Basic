Attribute VB_Name = "Module2"
Option Explicit

Public Sub Fill()
  Set Kept = New Class1
  Kept.Name = "kept"
End Sub

Public Sub Show()
  Console.WriteLine Module1.Kept.Greet("Module2") & ", " & Kept.Name
End Sub
