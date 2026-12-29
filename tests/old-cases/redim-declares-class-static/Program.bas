Option Explicit
Sub Main()
  Dim K1 As Kid
  Dim K2 As Kid
  Console.Show
  Set K1 = New Kid
  K1.Tick True
  K1.Tick False
  Set K2 = New Kid
  K2.Tick True
  K1.Tick False
  K2.Tick False
  K1.Plain
  K1.Plain
End Sub
