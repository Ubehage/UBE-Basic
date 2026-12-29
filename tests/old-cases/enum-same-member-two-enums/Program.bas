Enum E1
  Dup = 1
  Solo = 3
End Enum
Enum E2
  Dup = 2
End Enum

Sub Main()
  Console.Show
  Dim Solo As Long
  Solo = 77
  Console.WriteLine Solo & " " & E1.Solo & " " & E1.Dup & " " & E2.Dup
End Sub
