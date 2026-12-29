Attribute VB_Name = "ConsoleUse"
Option Explicit
Option Console
' The Console object over pipes and files. Run it with ConsoleUse.in as its input; its output is ConsoleUse.txt.

Private WithNew As New Console

Private Function Codes(K As String) As String
    Dim i As Long
    For i = 1 To Len(K)
        Codes = Codes & " " & (AscW(Mid$(K, i, 1)) And 65535)
    Next
End Function

Private Sub Work(ByVal N As Long)
    Dim c As New Console, i As Long
    c.Show
    For i = 1 To 200
        c.WriteLine "thread " & String$(40, Chr$(64 + N))
    Next
End Sub

Sub Main()
    Dim s As String, i As Long, x As Console, t(1 To 4) As Thread
    On Error Resume Next
    Console.WriteLine "not shown"
    i = Err.Number: Err.Clear
    Console.Show
    Console.Show
    Console.WriteLine "before Show: " & i
    WithNew.WriteLine "not shown"
    Console.WriteLine "New: " & Err.Number: Err.Clear
    WithNew.Show
    WithNew.WriteLine "New shown"
    Set x = New Console
    x.Show
    x.WriteText "a text "
    x.WriteLine
    Console.Close
    s = "kept"
    s = Console.ReadLine()
    x.WriteLine "after Close: " & Err.Number & " " & s: Err.Clear
    Console.Close
    x.WriteLine "Close again: " & Err.Number: Err.Clear
    Set Console = Nothing
    Console.InKey
    x.WriteLine "after Nothing: " & Err.Number: Err.Clear
    Console.Show

    ' values are converted as CStr does
    Console.WriteLine 1.5
    Console.WriteLine True
    Console.WriteLine Text:="named"
    Console.WriteLine Null
    Console.WriteLine "Null: " & Err.Number
    Err.Clear
    Error 11
    Console.WriteLine "Err stays " & Err.Number
    Err.Clear
    Console.WriteLine "Ωж漢" & ChrW$(&HD83D) & ChrW$(&HDE00) & " half " & ChrW$(&HD83D) & "."

    ' colors write nothing here, and are checked all the same
    Console.Color 14, 1
    Console.Color , 16
    Console.WriteLine "Color 16: " & Err.Number: Err.Clear
    Console.ColorRGB &H1000000
    Console.WriteLine "ColorRGB too high: " & Err.Number: Err.Clear
    Console.ColorRGB Back:=RGB(1, 2, 3)
    Console.ResetColor

    ' lines: CR LF, LF and CR end them; keys and lines take turns
    For i = 1 To 6
        s = Console.ReadLine()
        Console.WriteLine i & Codes(s)
    Next
    Console.WriteLine "key" & Codes(Console.ReadKey())
    Console.WriteLine "key" & Codes(Console.InKey())
    Console.WriteLine "key" & Codes(Console.InKey())
    Console.WriteLine "key" & Codes(Console.InKey())
    Console.WriteLine "at the end: " & Console.AtEnd()
    Console.WriteLine "bad bytes" & Codes(Console.ReadLine())
    Console.WriteLine "last" & Codes(Console.ReadLine())
    Console.WriteLine "at the end: " & Console.AtEnd()
    Console.WriteLine "errors " & Err.Number
    s = "kept"
    s = Console.ReadLine()
    Console.WriteLine "ReadLine: " & Err.Number & " " & s: Err.Clear
    s = Console.ReadKey()
    Console.WriteLine "ReadKey: " & Err.Number & " " & s: Err.Clear
    s = Console.InKey()
    Console.WriteLine "InKey: " & Err.Number & " [" & s & "]"

    ' lines of threads do not mix
    For i = 1 To 4
        Set t(i) = CallNew Work(i)
    Next
    For i = 1 To 4
        t(i).Wait
    Next
    Console.WriteLine "end"
End Sub
