Attribute VB_Name = "Program"
Option Explicit

'A number, Boolean, Double, Date or Currency put in by the Mid statement becomes its text first.
Sub Main()
  Dim S As String, V As Variant, O As Object
  Console.Show
  On Error Resume Next
  S = "abcdef": Mid$(S, 1) = 5: Console.WriteLine "5 [" & S & "] " & Err.Number
  S = "abcdef": Mid$(S, 2) = 12345678: Console.WriteLine "long [" & S & "] " & Err.Number
  S = "abcdef": Mid$(S, 2, 2) = True: Console.WriteLine "true [" & S & "] " & Err.Number
  S = "abcdef": Mid$(S, 1) = 1.5: Console.WriteLine "1.5 [" & S & "] " & Err.Number
  S = "abcdefghijk": Mid$(S, 1) = #1/2/2000#: Console.WriteLine "date [" & S & "] " & Err.Number
  S = "abcdef": Mid$(S, 1) = 2.5@: Console.WriteLine "cur [" & S & "] " & Err.Number
  S = "abcdef": Mid(S, 3, 1) = 789: Console.WriteLine "mid 789 [" & S & "] " & Err.Number
  V = "abcdef": Mid(V, 1) = 42: Console.WriteLine "variant [" & V & "] " & Err.Number
  S = "abcdef": Mid$(S, 1) = 1 / 0: Console.WriteLine "fail [" & S & "] " & Err.Number
End Sub
