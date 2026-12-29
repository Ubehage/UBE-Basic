' Linux's version (Linux has no kernel32's SetLastError): a Declare Sub, libc's memcpy (its result left unused),
' called with and without Call; it copies 2, then 4, into T, which the program reads as GetLastError was read.
Declare Sub CopyLong Lib "libc.so.6" Alias "memcpy" (ByRef Target As Long, ByRef Source As Long, ByVal Bytes As LongPtr)
Function Main() As Long
  Dim T As Long
  CopyLong T, 2, 4
  Main = T
  Call CopyLong(T, 4, 4)
  Main = Main + T
End Function
