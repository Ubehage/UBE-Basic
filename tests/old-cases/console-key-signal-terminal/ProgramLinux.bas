' Ctrl+C while ReadKey waits (0.0.293): the terminal gets its settings back (line editing and echo) before the
' signal acts. The program's own SIGINT handler (a callback) looks at the terminal when it runs: until 0.0.293 it
' ran in ReadKey's read, with the terminal still giving keys at once (no ICANON), and a program ended by Ctrl+C
' there left the terminal so for whatever started it. Then q ends ReadKey.
Private Declare Function LibcSignal Lib "libc.so.6" Alias "signal" (ByVal Number As Long, ByVal Handler As LongPtr) As LongPtr
Private Declare Function LibcTcGetAttr Lib "libc.so.6" Alias "tcgetattr" (ByVal Fd As Long, ByVal Settings As LongPtr) As Long

Private Seen As String

' SIGINT's handler: notes whether the terminal gives lines (ICANON, 2 of c_lflag at byte 12) and shows what is typed
' (ECHO, 8).
Private Sub OnInterrupt(ByVal Number As Long)
  Dim Settings(0 To 63) As Byte

  If (LibcTcGetAttr(0, VarPtr(Settings(0))) <> 0) Then
    Seen = "no terminal"
  ElseIf ((Settings(12) And 10) = 10) Then
    Seen = "lines and echo, as before ReadKey"
  Else
    Seen = "keys at once without echo, as in ReadKey"
  End If
End Sub

Function Main() As Long
  Dim K As String

  Console.Show
  Call LibcSignal(2, AddressOf OnInterrupt)
  Console.WriteLine "press Ctrl+C, then q"
  K = Console.ReadKey()
  Console.WriteLine "key " & CStr(AscW(K)) & "; when Ctrl+C came, the terminal gave " & Seen
  Main = 3
End Function
