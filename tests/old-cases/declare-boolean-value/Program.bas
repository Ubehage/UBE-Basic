Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Boolean
Function Main() As Long
  If Not CloseHandle(0) Then Main = 1
End Function
