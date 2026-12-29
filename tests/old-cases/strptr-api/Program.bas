Declare Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Function Main() As Long
  Dim S As String
  S = "hello"
  Main = lstrlenW(StrPtr(S))
End Function
