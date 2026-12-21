' Linux's version (Linux has no kernel32's lstrlenW, and libc has no function for UTF-16 text): libc's memcmp reads
' the characters StrPtr gives. "hello" and its ending 0 (12 bytes) equal another String "hello" made apart, and
' differ from "hellp" first at the 5th character (memcmp's result below 0). 5 when all three hold.
Declare Function CompareBytes Lib "libc.so.6" Alias "memcmp" (ByVal A As LongPtr, ByVal B As LongPtr, ByVal Bytes As LongPtr) As Long
Function Main() As Long
  Dim S As String
  Dim T As String
  Dim U As String
  S = "hello"
  T = "hel" & "lo"
  U = "hellp"
  If (CompareBytes(StrPtr(S), StrPtr(T), 12) = 0) And (CompareBytes(StrPtr(S), StrPtr(U), 8) = 0) Then
    If CompareBytes(StrPtr(S), StrPtr(U), 10) < 0 Then Main = Len(S)
  End If
End Function
