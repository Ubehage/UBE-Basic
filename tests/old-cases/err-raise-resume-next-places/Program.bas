Option Explicit
Private Type R
  A As Long
End Type

Private Sub WithSelect()
  Dim X As R
  Dim I As Long
  On Error Resume Next
  With X
    Err.Raise 71
    .A = 5
    Console.WriteLine "with " & Err.Number & " " & .A
  End With
  For I = 1 To 2
    Select Case I
      Case 1
        Err.Raise 72
        Console.WriteLine "case1 " & Err.Number
      Case Else
        Err.Raise 73
        Console.WriteLine "caseelse " & Err.Number
    End Select
  Next I
  If I = 3 Then Err.Raise 74: Console.WriteLine "single-line if " & Err.Number
  Do While I < 5
    I = I + 1
    Err.Raise 75
  Loop
  Console.WriteLine "do " & I & " " & Err.Number
End Sub

Private Sub GoToAfter()
  Dim N As Long
  On Error Resume Next
  GoTo Skip
Back:
  Err.Raise 81
  Console.WriteLine "back after " & Err.Number
  Exit Sub
Skip:
  N = N + 1
  If N < 2 Then GoTo Back
End Sub

Private Sub GoToBeforeOn()
  Dim N As Long
Top:
  N = N + 1
  If N = 2 Then
    Err.Raise 82
    Console.WriteLine "goto-before not reached"
    Exit Sub
  End If
  On Error Resume Next
  Err.Raise 83
  Console.WriteLine "first pass " & Err.Number
  On Error GoTo 0
  GoTo Top
End Sub

Private Sub Raiser()
  Err.Raise 91
  Console.WriteLine "raiser not reached"
End Sub

Private Sub CallsRaiser()
  On Error Resume Next
  Raiser
  Console.WriteLine "callsraiser after " & Err.Number
End Sub

Private Sub NoOnError()
  Err.Raise 92
  Console.WriteLine "noonerror not reached"
End Sub

Private Sub OnlyResumeNext()
  On Error Resume Next
  NoOnError
  Console.WriteLine "onlyrn after " & Err.Number
End Sub

Private Sub State2()
  Static Calls As Long
  Calls = Calls + 1
  If Calls = 1 Then
    On Error Resume Next
    Err.Raise 94
    Console.WriteLine "state2 first " & Err.Number
    Exit Sub
  End If
  Err.Raise 95
  Console.WriteLine "state2 second not reached"
End Sub

Private Sub HandlerAndRN()
  On Error Resume Next
  Err.Raise 101
  Console.WriteLine "har 1 " & Err.Number
  On Error GoTo H
  Err.Raise 102
  Console.WriteLine "har 2 " & Err.Number
  On Error Resume Next
  Err.Raise 103
  Console.WriteLine "har 3 " & Err.Number
  Exit Sub
H:
  Console.WriteLine "har handler " & Err.Number
  Resume Next
End Sub

Function Ret() As Long
  On Error Resume Next
  Ret = 1
  Err.Raise 104
  Ret = Ret + 1
End Function

Sub Main()
  Dim O As C1
  Dim V As Long
  Console.Show
  On Error Resume Next
  Set O = New C1
  Console.WriteLine "main after new " & Err.Number
  Err.Clear
  O.M
  Console.WriteLine "main after m " & Err.Number
  V = O.P
  Console.WriteLine "main pget " & V & " " & Err.Number
  O.P = 9
  Set O = Nothing
  WithSelect
  GoToAfter
  Err.Clear
  GoToBeforeOn
  Console.WriteLine "main gotobefore " & Err.Number
  CallsRaiser
  OnlyResumeNext
  Err.Clear
  State2
  State2
  Console.WriteLine "main state2 " & Err.Number
  HandlerAndRN
  V = Ret()
  Console.WriteLine "ret " & V & " " & Err.Number
End Sub
