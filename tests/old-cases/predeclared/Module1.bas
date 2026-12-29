Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Sub Main()
  Console.Show
  Dim K As Kid
  Console.WriteLine "start"
  Kid.Name = "a"
  Console.WriteLine "name " & Kid.Name
  Set K = Kid
  Console.WriteLine "same " & (K Is Kid)
  Console.WriteLine "type " & TypeName(Kid)
  Kid.Show
  Set K = Nothing
  Console.WriteLine "nothing"
  Set Kid = Nothing
  Console.WriteLine "after"
  Console.WriteLine "is nothing " & (Kid Is Nothing)
  Console.WriteLine "name " & Kid.Name
  Set K = New Kid
  K.Name = "b"
  K.Show
  Set Kid = K
  Console.WriteLine "set " & Kid.Name
  Set K = Nothing
  Console.WriteLine "end"
End Sub
