Attribute VB_Name = "Module1"
Const A = 5

Function Main() As Long
  Const A = 50
  Const LA As Long = A + 1
  Main = A * 100 + Module1.A * 10 + LA - 50
End Function
