' The library's own calls of the system do not change Err.LastDllError: Strings made and freed; the first line
' written to standard output, whose GetConsoleMode fails inside the library (standard output is a pipe or a file
' here: LastError 6) while the line is written as it should be; and an Open of a file that is not there (its
' CreateFileW fails: LastError 2; the program gets error 53). Without the library's guard (modEmit: no LastDllError
' after a Declare of the library) the program would see one of those, not 1234.
Private Declare Sub SetLastError Lib "kernel32" (ByVal Code As Long)

Function Main() As Long
  Dim S As String
  Dim T As String
  SetLastError 1234
  S = "abc"
  T = S
  S = ""
  Console.Show
  Console.WriteLine "written"
  On Error Resume Next
  Open "no-such-file-ube.txt" For Input As #1
  If (Err.Number <> 53) Then Exit Function
  Main = Err.LastDllError
End Function
