Attribute VB_Name = "Module1"
Option Explicit

Private Sub SetNew(O As Object)
  Set O = New Other
  Console.WriteLine "  in setnew " & TypeName(O)
End Sub

Sub Main()
  Console.Show
  Dim K As Kid
  Set K = New Kid
  K.Name = "k"
  SetNew K
  Console.WriteLine "after " & TypeName(K) & " " & K.Name
  Set K = Nothing
  Console.WriteLine "end of main"
End Sub
