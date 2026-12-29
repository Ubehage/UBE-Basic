' Linux's version (Linux has no kernel32): Err.LastDllError is errno there. close(-1) fails with EBADF (9) as
' CloseHandle(0) fails with 6; SetLastError is a memcpy into errno's own place (__errno_location), so errno is the
' value when the call returns; getpid does not change errno, as GetTickCount keeps the last error. The same checks:
' after each call, kept through other statements and On Error, Err.Clear sets it to 0.
Declare Function CloseHandle Lib "libc.so.6" Alias "close" (ByVal Descriptor As Long) As Long
Declare Function ErrnoPlace Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Declare Sub CopyLong Lib "libc.so.6" Alias "memcpy" (ByVal Target As LongPtr, ByRef Source As Long, ByVal Bytes As LongPtr)
Declare Function GetPid Lib "libc.so.6" Alias "getpid" () As Long
Sub SetLastError(ByVal Code As Long)
  CopyLong ErrnoPlace(), Code, 4
End Sub
Function Main() As Long
  Dim X As Long
  Dim Ok As Boolean
  Dim I As Long
  Dim W As Long128
  Dim V As Variant
  Ok = (Err.LastDllError = 0)
  X = CloseHandle(-1)
  If Err.LastDllError <> 9 Then Ok = False
  If Err.Number <> 0 Then Ok = False
  X = 1
  On Error GoTo 0
  If Err.LastDllError <> 9 Then Ok = False
  SetLastError 77
  If Err.LastDllError <> 77 Then Ok = False
  SetLastError 0
  X = GetPid()
  If Err.LastDllError <> 0 Then Ok = False
  SetLastError 5
  Err.Clear
  If Err.LastDllError <> 0 Then Ok = False
  'A Variant operation of Long128s that does not fit one gives a Double; the library catches the overflow
  '(OperateLong128) and keeps the last error (up to 0.0.301 its Err.Clear set it to 0).
  SetLastError 22
  W = 1
  For I = 1 To 100
    W = (W * 2)
  Next
  V = W
  V = (V * V)
  If Err.LastDllError <> 22 Then Ok = False
  If Err.Number <> 0 Then Ok = False
  If VarType(V) <> vbDouble Then Ok = False
  If Ok Then Main = 1
End Function
