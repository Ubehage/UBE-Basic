Option Explicit
Dim C As Currency
Dim I As Integer
Dim V As Variant
Dim LL As LongLong
Sub Try(ByVal Which As String)
  On Error GoTo Failed
  Select Case Which
    Case "a"
      Select Case C
        Case 1E+20
          Console.WriteLine "a 1E+20 matched"
        Case Else
          Console.WriteLine "a else"
      End Select
    Case "b"
      Select Case C
        Case "922337203685478"
          Console.WriteLine "b text matched"
        Case Else
          Console.WriteLine "b else"
      End Select
    Case "c"
      Select Case C
        Case 1.00001
          Console.WriteLine "c 1.00001 matched"
        Case Else
          Console.WriteLine "c else"
      End Select
    Case "d"
      Select Case C
        Case Is < 1.00001
          Console.WriteLine "d Is < 1.00001 matched"
        Case Else
          Console.WriteLine "d else"
      End Select
    Case "e"
      Select Case C
        Case 1.00001 To 2
          Console.WriteLine "e 1.00001 To 2 matched"
        Case Else
          Console.WriteLine "e else"
      End Select
    Case "g"
      Select Case C
        Case "abc"
          Console.WriteLine "g abc matched"
        Case Else
          Console.WriteLine "g else"
      End Select
    Case "h"
      Select Case I
        Case 1.4
          Console.WriteLine "h 1.4 matched"
        Case Else
          Console.WriteLine "h else"
      End Select
    Case "l"
      Select Case C
        Case LL
          Console.WriteLine "l LongLong matched"
        Case Else
          Console.WriteLine "l else"
      End Select
    Case "m"
      Select Case V
        Case 1E+20
          Console.WriteLine "m 1E+20 matched"
        Case 1.00001
          Console.WriteLine "m 1.00001 matched"
        Case Else
          Console.WriteLine "m else"
      End Select
    Case "n"
      Select Case V
        Case -1E+20 To 1E+20
          Console.WriteLine "n -1E+20 To 1E+20 matched"
        Case Else
          Console.WriteLine "n else"
      End Select
  End Select
  Exit Sub
Failed:
  Console.WriteLine Which & " error " & Err.Number
End Sub
Sub Main()
  Console.Show
  C = 1@
  I = 1
  V = C
  LL = 1000000000000000
  Try "a"
  Try "b"
  Try "c"
  Try "d"
  Try "e"
  Try "g"
  Try "h"
  Try "l"
  Try "m"
  Try "n"
  Console.WriteLine "end"
End Sub
