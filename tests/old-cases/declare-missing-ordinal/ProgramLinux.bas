' Linux's version: Linux libraries have no ordinals, so any #n finds nothing in libc.so.6: error 453, for #65000 and
' for #1 (shown, as 453 is no 8-bit exit code).
Declare Sub NoEntry Lib "libc.so.6" Alias "#65000" ()
Declare Sub FirstEntry Lib "libc.so.6" Alias "#1" ()
Sub Main()
  On Error Resume Next
  Dim First As Long
  Dim Later As Long
  NoEntry
  First = Err.Number
  Err.Clear
  FirstEntry
  Later = Err.Number
  Console.Show
  Console.WriteLine CStr(First) & " " & CStr(Later)
End Sub
