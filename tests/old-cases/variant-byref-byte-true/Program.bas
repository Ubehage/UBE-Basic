' True stored into a Byte passed to a ByRef Variant parameter is 255, as VB6 stores it (0.0.176; 0.0.175 gave
' error 6): a variable, an array's element and a record's member; False is 0; an Integer gets -1.
Option Explicit

Private Type Holder
  B As Byte
End Type

Sub Main()
  Dim B As Byte
  Dim A(2) As Byte
  Dim R As Holder
  Dim I As Integer
  Console.Show
  On Error Resume Next
  Change B, True
  Console.WriteLine "1 " & B & " " & Err.Number
  Change A(1), True
  Console.WriteLine "2 " & A(1) & " " & Err.Number
  Change R.B, True
  Console.WriteLine "3 " & R.B & " " & Err.Number
  Change B, False
  Console.WriteLine "4 " & B & " " & Err.Number
  Change I, True
  Console.WriteLine "5 " & I & " " & Err.Number
End Sub

Sub Change(P As Variant, ByVal Value As Boolean)
  P = Value
End Sub
