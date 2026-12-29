Attribute VB_Name = "Program"
Option Explicit

'Shows a ByRef String and writes into it.
Sub SStr(S As String)
  Console.WriteLine "str " & S
  S = "w"
End Sub

'Shows a ByRef Long.
Sub SLng(N As Long)
  Console.WriteLine "lng " & CStr(N)
End Sub

'What CStr, CVar and the like give is a value, not a variable: it goes to a ByRef parameter as a copy.
Sub Main()
  Dim V As Variant
  Console.Show
  V = 5
  SStr CStr(V)
  SLng CVar("7")
  SLng CLng(V)
  Console.WriteLine "V " & CStr(V)
End Sub
