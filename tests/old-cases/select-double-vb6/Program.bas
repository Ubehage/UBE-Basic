Option Explicit
Private Function Pick(ByVal What As String) As String
  Pick = What
End Function
Sub Main()
  Console.Show
  Dim D As Double, F As Single, L As Long, I As Integer, R As String, LL As Long
  D = 0.1 + 0.2
  Select Case D
    Case 0.3: R = "0.3"
    Case Else: R = "else"
  End Select
  Console.WriteLine "D=.1+.2 Case .3: " & R
  F = 0.1
  Select Case F
    Case 0.1: R = "0.1"
    Case Else: R = "else"
  End Select
  Console.WriteLine "F=.1 Case .1: " & R
  D = 0.1
  Select Case F
    Case D: R = "D"
    Case Else: R = "else"
  End Select
  Console.WriteLine "F=.1 Case D=.1: " & R
  Select Case D
    Case F: R = "F"
    Case Else: R = "else"
  End Select
  Console.WriteLine "D=.1 Case F=.1: " & R
  Select Case D
    Case CSng(0.1): R = "CSng"
    Case Else: R = "else"
  End Select
  Console.WriteLine "D=.1 Case CSng(.1): " & R
  L = 2
  Select Case L
    Case 2.4: R = "2.4"
    Case Else: R = "else"
  End Select
  Console.WriteLine "L=2 Case 2.4: " & R
  Select Case L
    Case 1.5 To 2.4: R = "1.5 To 2.4"
    Case Else: R = "else"
  End Select
  Console.WriteLine "L=2 Case 1.5 To 2.4: " & R
  Select Case L
    Case 2.5 To 3: R = "2.5 To 3"
    Case Else: R = "else"
  End Select
  Console.WriteLine "L=2 Case 2.5 To 3: " & R
  Select Case L
    Case Is > 1.5: R = "Is > 1.5"
    Case Else: R = "else"
  End Select
  Console.WriteLine "L=2 Case Is > 1.5: " & R
  Select Case L
    Case Is < 2.4: R = "Is < 2.4"
    Case Else: R = "else"
  End Select
  Console.WriteLine "L=2 Case Is < 2.4: " & R
  D = 2.5
  Select Case D
    Case 2: R = "2"
    Case 3: R = "3"
    Case 2 To 3: R = "2 To 3"
    Case Else: R = "else"
  End Select
  Console.WriteLine "D=2.5 Case 2 / 3 / 2 To 3: " & R
  Select Case D
    Case 1, 2.5, 3: R = "list"
    Case Else: R = "else"
  End Select
  Console.WriteLine "D=2.5 Case 1, 2.5, 3: " & R
  I = 3
  Select Case I
    Case 2.5 To 3.5: R = "2.5 To 3.5"
    Case Else: R = "else"
  End Select
  Console.WriteLine "I=3 Case 2.5 To 3.5: " & R
  On Error Resume Next
  R = "none"
  Select Case L
    Case 1E+20: R = "1E20"
    Case Else: R = "else"
  End Select
  Console.WriteLine "L=2 Case 1E20: " & R & " err=" & Err.Number
  Err.Clear
  R = "none"
  Select Case 1E+300
    Case 1: R = "1"
    Case Else: R = "else"
  End Select
  Console.WriteLine "1E300 Case 1: " & R & " err=" & Err.Number
  Err.Clear
  R = "none"
  I = 3
  Select Case I
    Case 100000.5: R = "big"
    Case Else: R = "else"
  End Select
  Console.WriteLine "I=3 Case 100000.5: " & R & " err=" & Err.Number
  Err.Clear
  On Error GoTo 0
  F = 16777217
  Select Case F
    Case 16777217: R = "16777217"
    Case Else: R = "else"
  End Select
  Console.WriteLine "F=16777217 Case 16777217: " & R
  LL = 16777217
  Select Case F
    Case LL: R = "LL"
    Case Else: R = "else"
  End Select
  Console.WriteLine "F=16777217 Case Long 16777217: " & R
  Select Case LL
    Case F: R = "F"
    Case Else: R = "else"
  End Select
  Console.WriteLine "Long 16777217 Case F: " & R
  D = 0.5
  Select Case D
    Case Is >= 0.5: R = ">="
    Case Else: R = "else"
  End Select
  Console.WriteLine "D=.5 Case Is >= .5: " & R
  D = -0#
  Select Case D
    Case 0: R = "0"
    Case Else: R = "else"
  End Select
  Console.WriteLine "D=-0 Case 0: " & R
  Select Case True
    Case D < 1: R = "D < 1"
    Case Else: R = "else"
  End Select
  Console.WriteLine "True Case D<1: " & R
  Select Case 7 / 2
    Case 3.5: R = "3.5"
    Case Else: R = "else"
  End Select
  Console.WriteLine "7/2 Case 3.5: " & R
  On Error Resume Next
  On Error Resume Next
  R = "none"
  Select Case 1 / D - 1 / D + 1 / (D - D)
    Case 1: R = "1"
    Case Else: R = "else"
  End Select
  Console.WriteLine "error in value: " & R & " " & Err.Number
  On Error GoTo 0
  F = 2.75
  Select Case F
    Case Is < 1, 5 To 6: R = "low"
    Case 2.5 To CDbl(2.75): R = "2.5 To 2.75"
    Case Else: R = "else"
  End Select
  Console.WriteLine "F=2.75: " & R
  For L = 1 To 4
    Select Case L / 2
      Case Is < 1: R = "below 1"
      Case 1: R = "1"
      Case 1.5, 2: R = "1.5 or 2"
    End Select
    Console.WriteLine L & " / 2: " & R
  Next L
End Sub
