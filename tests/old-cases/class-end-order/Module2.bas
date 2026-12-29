Attribute VB_Name = "Module2"
Option Explicit

Private H2() As Class1
Private W1 As Class1

Public Sub Fill()
  Dim X As Class1
  Set X = New Class1
  X.Name = "w1"
  Set W1 = X
  ReDim H2(0 To 0)
  Set X = New Class1
  X.Name = "h2"
  Set H2(0) = X
End Sub
