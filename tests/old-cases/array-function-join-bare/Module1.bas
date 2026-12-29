Attribute VB_Name = "Module1"
Option Explicit

Private Function Words() As String()
  Dim T(1 To 3) As String
  T(1) = "a": T(2) = "b": T(3) = "c"
  Words = T
End Function

Sub Main()
  Console.Show
  Console.WriteLine "join " & Join(Words, "-")
End Sub
