Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Console.Show
  Dim B As Box
  Dim Count As Long
  Set B = New Box
  B.Name = "b"
  Console.WriteLine "describe " & B.Describe()
  B.Fill 5
  B.Link "o"
  With B
    Console.WriteLine "other " & .Other.Name & " " & .Other.Describe()
    Set .Other = Nothing
    Console.WriteLine "other gone"
  End With
  Set B = Nothing
  Console.WriteLine "end of main"
End Sub
