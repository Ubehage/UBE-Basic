Declare Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Declare Function GetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
Function Main() As Long
  Dim Name As String
  Dim Value As String
  Dim Buffer As String
  Dim Length As Long
  Name = "UBE_STRPTR_TEST" & vbNullChar
  Value = "Hello, World"
  If SetEnvironmentVariableW(StrPtr(Name), StrPtr(Value)) = 0 Then Exit Function
  Buffer = String$(100, 0)
  Length = GetEnvironmentVariableW(StrPtr(Name), StrPtr(Buffer), Len(Buffer))
  If Left$(Buffer, Length) = Value Then Main = 1
End Function
