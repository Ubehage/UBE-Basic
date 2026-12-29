Public Enum E
  A = 1 ' a comment
  ' a line of comment

  B
End Enum
Private Enum F
  C = 7
End Enum
Global Enum G
  D
End Enum

Sub Main()
  Console.Show
  Console.WriteLine A & " " & B & " " & C & " " & D
End Sub
