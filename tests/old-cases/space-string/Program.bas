' Space of a String reads it as a number (0.0.282; refused since 0.0.107), as VB6 does.
Option Explicit
Function Main() As Long
  Dim S As String
  S = Space$("4")
  Main = Len(S)
End Function
