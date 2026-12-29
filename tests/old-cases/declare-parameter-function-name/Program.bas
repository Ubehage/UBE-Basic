Declare Function GetTickCount64 Lib "kernel32" () As LongLong
Declare Function lstrlenW Lib "kernel32" (ByVal Left As String) As Long
Function Main() As Long
  If (GetTickCount64() > 0) Then Main = lstrlenW("abcd") + Len(Left$("xy", 1))
End Function
