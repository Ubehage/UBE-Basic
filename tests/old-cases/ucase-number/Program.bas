' UCase of a number makes it a String first (0.0.282; refused since 0.0.107), as VB6 does.
Option Explicit
Function Main() As Long
  Dim S As String
  S = UCase(12)
  Main = CLng(S)
End Function
