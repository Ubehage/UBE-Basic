Const First = "c1"
Private N As Long
Private V As String

Function Count() As String
  N = N + 1
  Count = "c" & N
End Function

Function Changes() As String
  V = "other"
  Changes = "zzz"
End Function

Function Main() As Long
  Select Case Count()
    Case "c0", "c2"
      Main = 100
    Case First
      Main = 1
  End Select
  If Count() = "c2" Then Main = Main + 2
  V = "abc"
  Select Case V
    Case Changes(), "other"
      Main = Main + 100
    Case "abc"
      Main = Main + 4
  End Select
  Select Case V & ""
    Case "other"
      Main = Main + 8
  End Select
End Function
