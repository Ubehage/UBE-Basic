Declare Sub SetLastError Lib "kernel32" (ByVal dwErrCode As Long)
Declare Function GetLastError Lib "kernel32" () As Long
Function Main() As Long
  SetLastError 2
  Main = GetLastError()
  Call SetLastError(4)
  Main = Main + GetLastError()
End Function
