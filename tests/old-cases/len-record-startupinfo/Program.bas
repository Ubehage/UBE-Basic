Type STARTUPINFO
  cb As Long
  lpReserved As String
  lpDesktop As String
  lpTitle As String
  dwX As Long
  dwY As Long
  dwXSize As Long
  dwYSize As Long
  dwXCountChars As Long
  dwYCountChars As Long
  dwFillAttribute As Long
  dwFlags As Long
  wShowWindow As Integer
  cbReserved2 As Integer
  lpReserved2 As LongPtr
  hStdInput As LongPtr
  hStdOutput As LongPtr
  hStdError As LongPtr
End Type

'si.cb = Len(si) gives the 104 bytes 64-bit Windows needs (VB6: 68).
Function Main() As Long
  Dim si As STARTUPINFO
  si.cb = Len(si)
  If (LenB(si) = 104) Then Main = si.cb
End Function
