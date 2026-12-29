Private Declare Function GetTickCount Lib "kernel32" () As Long
Function Main() As Long
  Dim T As Long
  T = GetTickCount()
  If T <> 0 Then Main = 1
End Function
