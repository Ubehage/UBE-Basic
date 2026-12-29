Option Console
Sub Main(): Console.Show
    Console.WriteLine "main starts a thread"
    CallNew Broken(3)
End Sub

Sub Broken(ByVal N As Long)
    Dim x As Long
    x = N \ 0
    Console.WriteLine "not reached"
End Sub
