Attribute VB_Name = "ConsoleKeysEnd"
Option Explicit
Option Console
' Ends in the way its argument names while the terminal gives keys; console-terminal.py looks whether the terminal has its own
' settings again.
Sub Main()
    Dim k As String
    Console.Show
    k = Console.InKey()
    Console.WriteLine "<ready>"
    Select Case Command$
    Case "end": End
    Case "error": Error 5
    Case "wait": k = Console.ReadKey()
    Case "close": Console.Close: Do: Loop
    End Select
End Sub
