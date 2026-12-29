Option Explicit

'The clock setters pass their error up to the statement (T38, 0.0.223): a year before 1601 is error 5, which
'Platform gives before it asks the system, so the PC's clock is never touched. Before, the error ended only
'the library's own statement: the handler never ran and Err was 5. Each Function gives the error its handler
'got (0 when none ran).

Private Function SetToday(ByVal D As Date) As Long
  On Error GoTo Failed
  Date = D
  Exit Function
Failed:
  SetToday = Err.Number
End Function

Private Function SetTodayText(ByVal Text As String) As Long
  On Error GoTo Failed
  Date$ = Text
  Exit Function
Failed:
  SetTodayText = Err.Number
End Function

Sub Main()
  Console.Show
  Console.WriteLine "Date = 1500: " & SetToday(DateSerial(1500, 1, 1))
  Console.WriteLine "Date$ = 1500: " & SetTodayText("01-01-1500")
End Sub
