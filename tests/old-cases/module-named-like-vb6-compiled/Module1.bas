Attribute VB_Name = "Module1"
Sub Main()
  Console.Show
  Console.WriteLine CStr(Len("abc")) & " " & CStr(5) & " " & CStr(Sgn(-3)) & " " & CStr(Abs(-2)) & " " & CStr(CInt(2.6)) & " " & CStr(StrComp("a", "b")) & " " & CStr(Int(-2.5))
End Sub
