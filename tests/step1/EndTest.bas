Option Console
Function Main() As Long: Console.Show
    Main = 9
    On Error GoTo Failed
    Console.WriteLine "before End"
    Stopper
    Console.WriteLine "not reached"
    Exit Function
Failed:
    Console.WriteLine "End must not reach a handler"
End Function

Sub Stopper()
    End
End Sub
