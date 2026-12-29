' VB6's Error function (0.0.179): Error, Error() and Error$ alone give the text of the current error, as Err.Description
' (owner, 2026-12-14), also a text of the program's own; Error(n) and Error$(n) give VB6's text for n ("" for 0,
' "Application-defined or object-defined error" below 0 and for a number without a text), n read as a whole
' number where it is called (half to even; error 13, 94, 6 skip the statement), error 6 above 65535. Err stays.
' Not here: Error(Empty), which VB6 makes ""; UBE takes Empty only into a Variant so far.
Option Explicit

Sub Main()
  Dim S As String
  Dim V As Variant
  Dim D As Double

  Console.Show
  On Error Resume Next
  S = Error
  Console.WriteLine "1 [" & S & "] [" & Error$ & "]"
  Fail 9, ""
  S = Error
  Console.WriteLine "2 " & S & " | " & Error$ & " | " & (Error = Err.Description) & " " & Err.Number
  Console.WriteLine "3 " & Error(6) & " | " & Error$(11) & " | " & Err.Number
  Err.Clear
  Fail 5, "Own text"
  Console.WriteLine "4 [" & Error & "] " & Err.Number
  Err.Clear
  Console.WriteLine "5 [" & Error(0) & "] [" & Error(1) & "] [" & Error(1000) & "] [" & Error(65535) & "]"
  Console.WriteLine "6 [" & Error(-1) & "] [" & Error(-2147483647) & "] [" & Error(True) & "]"
  Console.WriteLine "7 [" & Error(3) & "] [" & Error(20) & "] [" & Error(35) & "] [" & Error(51) & "] [" & Error(94) & "] [" & Error(429) & "]"
  D = 13.6
  V = 91
  Console.WriteLine "8 [" & Error(D) & "] [" & Error(V) & "] [" & Error("13") & "] [" & Error(2.5) & "]"
  Console.WriteLine "9 [" & Error(ErrorNumber:=7) & "] " & VarType(Error) & " " & VarType(Error$(5)) & " " & Err.Number
  S = "k"
  S = Error(65536)
  Console.WriteLine "10 " & Err.Number & " [" & S & "]"
  Err.Clear
  S = "k"
  D = 65535.5
  S = Error(D)
  Console.WriteLine "11 " & Err.Number & " [" & S & "]"
  Err.Clear
  S = "k"
  D = 2147483648#
  S = Error(D)
  Console.WriteLine "12 " & Err.Number & " [" & S & "]"
  Err.Clear
  S = "k"
  V = Null
  S = Error(V)
  Console.WriteLine "13 " & Err.Number & " [" & S & "]"
  Err.Clear
  S = "k"
  V = "x"
  S = Error(V)
  Console.WriteLine "14 " & Err.Number & " [" & S & "]"
  Err.Clear
  Fail 11, ""
  Err.Clear
  Console.WriteLine "15 [" & Error & "]"
  Fail 9, ""
  Console.WriteLine "16 [" & Error() & "] [" & Error$() & "]"
End Sub

Sub Fail(ByVal Number As Long, ByVal Text As String)
  If (Len(Text) = 0) Then Err.Raise Number Else Err.Raise Number, , Text
End Sub
