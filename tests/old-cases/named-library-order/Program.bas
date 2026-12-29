Private Trail As String

Private Function T(ByVal Tag As String, ByVal Value As Variant) As Variant
  Trail = Trail & Tag
  T = Value
End Function

Private Sub Show(ByVal Name As String, ByVal Result As Variant)
  Console.WriteLine Name & " " & Trail & " -> " & CStr(Result)
  Trail = ""
End Sub

Sub Main()
  Console.Show
  Show "mid", Mid(Start:=T("a", 2), String:=T("b", "xyz"))
  Show "mid$", Mid$(Length:=T("a", 1), String:=T("b", "xyz"), Start:=T("c", 2))
  Show "split", Join(Split(Limit:=T("a", 2), Expression:=T("b", "a,b,c"), Delimiter:=T("c", ",")), "|")
  Show "format", Format(Format:=T("a", "0.00"), Expression:=T("b", 1.5))
  Show "replace", Replace(Replace:=T("a", "Q"), Find:=T("b", "b"), Expression:=T("c", "abcb"), Count:=T("d", 1))
  Show "instrrev", InStrRev(StringMatch:=T("a", "b"), StringCheck:=T("b", "abcb"))
  Show "iif", IIf(FalsePart:=T("a", 1), TruePart:=T("b", 2), Expression:=T("c", True))
End Sub
