Attribute VB_Name = "ConsoleTerm"
Option Explicit
Option Console
' The Console object on a Linux terminal: run by console-terminal.py, which types what the lines in <> ask for.

Private Function Codes(K As String) As String
    Dim i As Long
    For i = 1 To Len(K)
        If i > 1 Then Codes = Codes & " "
        Codes = Codes & (AscW(Mid$(K, i, 1)) And 65535)
    Next
End Function

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds: Loop
End Sub

Sub Main()
    Dim s As String, k As String, i As Long
    Console.Show
    Console.WriteLine "<line>"
    s = Console.ReadLine()
    Console.WriteLine "line " & s
    Console.WriteLine "none [" & Console.InKey() & "]"
    Console.WriteLine "<keys>"
    s = ""
    Do
        k = Console.ReadKey()
        s = s & "|" & Codes(k)
    Loop Until k = "q"
    Console.WriteLine s
    Console.WriteLine "<ahead>"
    Pause 1
    s = ""
    Do
        k = Console.InKey()
        s = s & "|" & Codes(k)
    Loop Until k = ""
    Console.WriteLine s
    Console.WriteLine "<stop>"
    Console.WriteLine "after the stop " & Codes(Console.ReadKey())
    Console.WriteLine "<line2>"
    Console.WriteLine "line " & Console.ReadLine()
    Console.WriteLine "<eof>"
    Console.WriteLine "end " & Console.AtEnd()
    Console.Color 14, 1
    Console.WriteText "a"
    Console.ColorRGB RGB(250, 128, 0)
    Console.WriteText "b"
    Console.ResetColor
    Console.Color , 9
    Console.WriteText "c"
    Console.ResetColor
    Console.WriteLine "d"
    If Command$ = "" Then Exit Sub
    Console.Close
    Set Console = Nothing
End Sub
