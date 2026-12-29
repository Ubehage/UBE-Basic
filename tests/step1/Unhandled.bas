Option Console
Sub Main(): Console.Show
    Console.WriteLine "before"
    Inner
    Console.WriteLine "not reached"
End Sub

Sub Inner()
    Dim s As String
    s = "x"
    Err.Raise 5
End Sub
