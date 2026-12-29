Function Rec(ByVal N As Long) As String
  If N = 0 Then
    Rec = ""
  Else
    Rec = Rec(N - 1) & N
  End If
End Function

Function Main() As Long
  If Rec(5) = "12345" Then Main = 1
  If Len(Rec(1000)) = 2893 Then Main = Main + 2
End Function
