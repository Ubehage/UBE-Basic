' Linux's version (Linux has no kernel32's GetCurrentProcess, the -1 handle): libc's lseek on no file (-1) gives
' the 64-bit -1 (an off_t), as a LongPtr and, through an Alias, as a Long (VB6 code keeps handles in Longs).
Declare Function SeekOf Lib "libc.so.6" Alias "lseek" (ByVal Descriptor As Long, ByVal Offset As LongLong, ByVal Whence As Long) As LongPtr
Declare Function SeekOfL Lib "libc.so.6" Alias "lseek" (ByVal Descriptor As Long, ByVal Offset As LongLong, ByVal Whence As Long) As Long
Function Main() As Long
  If SeekOf(-1, 0, 0) = -1 Then Main = Main + 1
  If SeekOfL(-1, 0, 0) = -1 Then Main = Main + 2
End Function
