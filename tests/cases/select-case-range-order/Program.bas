Option Explicit

Private Function Txt(ByVal Name As String, ByVal T As String) As String
  Console.WriteLine "  read " & Name
  Txt = T
End Function

Private Function Num(ByVal Name As String, ByVal N As Double) As Double
  Console.WriteLine "  read " & Name
  Num = N
End Function

Private Function VarOf(ByVal Name As String, ByVal N As Variant) As Variant
  Console.WriteLine "  read " & Name
  VarOf = N
End Function

Sub Main()
  Console.Show
  Dim L As Long, S As String, V As Variant
  L = 7
  Console.WriteLine "numbers"
  Select Case L
    Case Num("lo", 10) To Num("hi", 20): Console.WriteLine "range match"
    Case Num("lo2", 1) To Num("hi2", 5), Num("e", 7): Console.WriteLine "list match"
    Case Num("f", 7): Console.WriteLine "f match"
  End Select
  Console.WriteLine "text"
  Select Case L
    Case Txt("lo", "10") To Txt("hi", "20"): Console.WriteLine "range match"
    Case Txt("a", "1"), Txt("b", "7"), Txt("c", "3"): Console.WriteLine "list match"
  End Select
  Console.WriteLine "strings"
  S = "b"
  Select Case S
    Case Txt("lo", "c") To Txt("hi", "d"): Console.WriteLine "range match"
    Case Else: Console.WriteLine "else"
  End Select
  S = "12"
  Select Case S
    Case Num("n1", 5), Num("n2", 12), Num("n3", 13): Console.WriteLine "number list match"
  End Select
  Console.WriteLine "variant"
  V = 7
  Select Case V
    Case VarOf("lo", 10) To VarOf("hi", 20): Console.WriteLine "range match"
    Case Else: Console.WriteLine "else"
  End Select
End Sub
