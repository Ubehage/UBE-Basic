Option Explicit
Const D1 As Date = "2000-01-02"
Const D2 As Date = " 2000-1-2  14:30 "
Const D3 As Date = "14:30:05"
Const D4 As Date = "0100-01-01"
Const D5 As Date = "9999-12-31 23:59:59"
Const D6 As Date = "1899-12-29 06:00"
Const D7 As Date = "0:0"

Sub Show(ByVal Name As String, ByVal Value As Date, ByVal Text As String)
  Console.WriteLine Name & " " & CStr(CDbl(Value)) & " " & CStr(Value) & " " & CStr(Value = CDate(Text)) & " " & CStr(VarType(Value))
End Sub

Sub Main()
  Console.Show
  Show "D1", D1, "2000-01-02"
  Show "D2", D2, " 2000-1-2  14:30 "
  Show "D3", D3, "14:30:05"
  Show "D4", D4, "0100-01-01"
  Show "D5", D5, "9999-12-31 23:59:59"
  Show "D6", D6, "1899-12-29 06:00"
  Show "D7", D7, "0:0"
End Sub
