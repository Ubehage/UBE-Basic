Enum E
  A = 3
End Enum
Declare Function GetTickCount Lib "kernel32" () As E

Function Main() As Long
  If (GetTickCount() <> 0) Then Main = 1
End Function
