'A windowed program (no Console=Yes) that ends with an error no handler takes: with standard error there, the message
'goes to it and no box opens.
Option Explicit

Function Main() As Long
  Dim S As String

  S = Mid$("abc", 0, 1)
  Main = 5
End Function
