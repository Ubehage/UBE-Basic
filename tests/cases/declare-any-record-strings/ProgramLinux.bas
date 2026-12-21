Option Explicit
'Linux's version: the C library's memmove in RtlMoveMemory's place. A record with a String for As Any goes as for a
'Declare's record parameter, its String as the address of its UTF-16 text (declare-record-strings has more): both
'empty here, then with text, each keeping a String of its own after the copy.
'The exit code says which check failed (7: all right). memset and strlen are declared as the Windows version
'declares RtlFillMemory and lstrlenW (a ByVal Byte, a ByVal As Any): they must compile.

Private Type TS
  S As String
End Type

Private Declare Function CopyMemory Lib "libc.so.6" Alias "memmove" (Dest As Any, Src As Any, ByVal Length As LongPtr) As LongPtr
Private Declare Function CopyLong Lib "libc.so.6" Alias "memmove" (Dest As LongPtr, Src As Any, ByVal Length As LongPtr) As LongPtr
Private Declare Sub FillMemory Lib "libc.so.6" Alias "memset" (Dest As Any, ByVal Fill As Byte, ByVal Length As LongPtr)
Private Declare Function StrLen Lib "libc.so.6" Alias "strlen" (ByVal P As Any) As LongPtr

Function Main() As Long
  Dim T As TS, U As TS, P As LongPtr
  Call CopyMemory(T, U, 8)
  If ((T.S <> "") Or (U.S <> "")) Then Main = 1: Exit Function
  U.S = "text"
  Call CopyMemory(T, U, 8)
  If ((T.S <> "text") Or (U.S <> "text")) Then Main = 2: Exit Function
  If (StrPtr(T.S) = StrPtr(U.S)) Then Main = 3: Exit Function
  Mid$(T.S, 1, 1) = "n"
  If ((T.S <> "next") Or (U.S <> "text")) Then Main = 4: Exit Function
  Call CopyLong(P, U, 8)
  If ((P = 0) Or (P = StrPtr(U.S))) Then Main = 5: Exit Function
  Main = 7
End Function
