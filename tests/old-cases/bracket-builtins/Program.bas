Option Explicit
Sub Main()
  Dim A(3) As Long
  Console.Show
  Console.WriteLine [CInt](2.6) & " " & [Len]("ab") & " " & [LenB]("ab") & " " & [IsArray](A) & " " & [Abs](-3)
  Console.WriteLine [InStr]("abc", "c") & " " & [Val]("12") & " " & [Sgn](-5) & " " & [CStr](7) & [StrReverse]("ab")
  Console.WriteLine [Join](Array("x", "y"), "-") & " " & [Replace]("aXa", "X", "b") & " " & [TypeName](1&) & " " & [VarType]("s")
  Console.WriteLine [IIf](True, "t", "f") & " " & [Year](DateSerial(2001, 2, 3)) & " " & [Asc]("A") & " " & [Int](-1.5) & " " & [Fix](-1.5)
End Sub
