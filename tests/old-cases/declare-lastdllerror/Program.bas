Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Declare Sub SetLastError Lib "kernel32" (ByVal dwErrCode As Long)
Declare Function GetTickCount Lib "kernel32" () As Long
Function Main() As Long
  Dim X As Long
  Dim Ok As Boolean
  Dim I As Long
  Dim W As Long128
  Dim V As Variant
  Ok = (Err.LastDllError = 0)
  X = CloseHandle(0)
  If Err.LastDllError <> 6 Then Ok = False
  If Err.Number <> 0 Then Ok = False
  X = 1
  On Error GoTo 0
  If Err.LastDllError <> 6 Then Ok = False
  SetLastError 77
  If Err.LastDllError <> 77 Then Ok = False
  SetLastError 0
  X = GetTickCount()
  If Err.LastDllError <> 0 Then Ok = False
  SetLastError 5
  Err.Clear
  If Err.LastDllError <> 0 Then Ok = False
  'A Variant operation of Long128s that does not fit one gives a Double; the library catches the overflow
  '(OperateLong128) and keeps the last error (up to 0.0.301 its Err.Clear set it to 0).
  SetLastError 87
  W = 1
  For I = 1 To 100
    W = (W * 2)
  Next
  V = W
  V = (V * V)
  If Err.LastDllError <> 87 Then Ok = False
  If Err.Number <> 0 Then Ok = False
  If VarType(V) <> vbDouble Then Ok = False
  If Ok Then Main = 1
End Function
