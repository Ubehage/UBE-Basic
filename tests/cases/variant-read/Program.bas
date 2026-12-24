' Reading a Variant's value into typed variables (0.0.96), as VB6 converts it (measured 2026-12-11): Empty is 0 or
' "", a String is read as a number, 2.5 and 3.5 round half to even, True is -1; 40000 into an Integer and 300
' into a Byte are error 6, "abc" into a Long and "Hello" into a Boolean error 13, Null error 94 (the variable
' keeps its value); Null & "x" is "x" and Null as a condition is False. Text has UBE's ISO dates.
Option Explicit
Sub Main()
  On Error Resume Next
  Console.Show
  Dim V
  Dim I As Integer
  Dim L As Long
  Dim Q As LongLong
  Dim B As Byte
  Dim F As Boolean
  Dim S As String
  Dim D As Double
  Dim G As Single
  Dim C As Currency
  Dim T As Date
  L = V
  S = V
  Console.WriteLine "Empty: " & L & " [" & S & "]"
  V = "12"
  L = V
  Console.WriteLine "12: " & L
  V = 2.5
  L = V
  Console.WriteLine "2.5: " & L
  V = 3.5
  L = V
  Console.WriteLine "3.5: " & L
  V = True
  L = V
  S = V
  Console.WriteLine "True: " & L & " " & S
  V = 40000
  I = 7
  I = V
  Console.WriteLine "40000 into Integer: " & Err.Number & " " & I
  Err.Clear
  V = "abc"
  L = 5
  L = V
  Console.WriteLine "abc: " & Err.Number & " " & L
  Err.Clear
  V = Null
  L = 9
  L = V
  Console.WriteLine "Null: " & Err.Number & " " & L
  Err.Clear
  Console.WriteLine "Null & x: " & V & "x"
  If V Then Console.WriteLine "Null is True" Else Console.WriteLine "Null is not True"
  V = 1.25
  D = V
  G = V
  C = V
  S = V
  Console.WriteLine D & " " & G & " " & C & " " & S
  V = #2024-03-05#
  T = V
  S = V
  Console.WriteLine T & " " & S
  V = 300
  B = 1
  B = V
  Console.WriteLine "300 into Byte: " & Err.Number & " " & B
  Err.Clear
  V = 123456789012#
  Q = V
  Console.WriteLine Q
  V = "Hello"
  Console.WriteLine V
  Console.WriteLine Len(V)
  F = V
  Console.WriteLine "Hello into Boolean: " & Err.Number
  Err.Clear
  V = 0
  Do While V
    Console.WriteLine "never"
  Loop
  V = "x"
  S = V & V
  Console.WriteLine S
End Sub
