' Linux's version (Linux has no kernel32's Set/GetEnvironmentVariableW; its environment is UTF-8 bytes): libc's
' setenv and getenv keep and find the value, and libc's iconv, a library that writes UTF-16 text, writes it into a
' String through StrPtr; the characters it wrote are read back from the String.
Declare Function SetEnv Lib "libc.so.6" Alias "setenv" (ByRef Name As Byte, ByRef Value As Byte, ByVal Overwrite As Long) As Long
Declare Function GetEnv Lib "libc.so.6" Alias "getenv" (ByRef Name As Byte) As LongPtr
Declare Function TextLength Lib "libc.so.6" Alias "strlen" (ByVal Text As LongPtr) As LongPtr
Declare Function IconvOpen Lib "libc.so.6" Alias "iconv_open" (ByRef ToCode As Byte, ByRef FromCode As Byte) As LongPtr
Declare Function Iconv Lib "libc.so.6" Alias "iconv" (ByVal Converter As LongPtr, ByRef InPlace As LongPtr, ByRef InLeft As LongPtr, ByRef OutPlace As LongPtr, ByRef OutLeft As LongPtr) As LongPtr
Declare Function IconvClose Lib "libc.so.6" Alias "iconv_close" (ByVal Converter As LongPtr) As Long

'Makes B the ASCII text S, ended by a 0.
Sub Fill(B() As Byte, ByVal S As String)
  Dim Index As Long
  ReDim B(Len(S))
  For Index = 1 To Len(S)
    B(Index - 1) = AscW(Mid$(S, Index, 1))
  Next Index
  B(Len(S)) = 0
End Sub

Function Main() As Long
  Dim Name() As Byte
  Dim Value As String
  Dim ValueBytes() As Byte
  Dim ToCode() As Byte
  Dim FromCode() As Byte
  Dim Buffer As String
  Dim Found As LongPtr
  Dim Converter As LongPtr
  Dim InPlace As LongPtr
  Dim InLeft As LongPtr
  Dim OutPlace As LongPtr
  Dim OutLeft As LongPtr
  Dim Length As Long
  Value = "Hello, World"
  Fill Name, "UBE_STRPTR_TEST"
  Fill ValueBytes, Value
  If SetEnv(Name(0), ValueBytes(0), 1) <> 0 Then Exit Function
  Found = GetEnv(Name(0))
  If Found = 0 Then Exit Function
  Fill ToCode, "UTF-16LE"
  Fill FromCode, "UTF-8"
  Converter = IconvOpen(ToCode(0), FromCode(0))
  If Converter = -1 Then Exit Function
  Buffer = String$(100, 0)
  InPlace = Found
  InLeft = TextLength(Found)
  OutPlace = StrPtr(Buffer)
  OutLeft = Len(Buffer) * 2
  If Iconv(Converter, InPlace, InLeft, OutPlace, OutLeft) <> 0 Then Exit Function
  Call IconvClose(Converter)
  Length = (200 - OutLeft) \ 2
  If (InLeft = 0) And (Left$(Buffer, Length) = Value) Then Main = 1
End Function
