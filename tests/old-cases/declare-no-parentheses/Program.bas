Declare Function GetTickCount CDecl Lib "kernel32" As Long
Function Main() As Long
  If GetTickCount <> 0 Then Main = 1
End Function
