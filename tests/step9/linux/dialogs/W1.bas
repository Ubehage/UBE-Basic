Attribute VB_Name = "W1"
Option Explicit
Option Console
Sub Main()
    Dim s As Variant
    Console.Show
    For Each s In Array("a{NOKEY}", "(ab", "a}", "{a", "{LEFT -1}", "a(b))", "{}", "[x")
        On Error Resume Next
        Err.Clear
        SendKeys CStr(s)
        Console.WriteLine s & " " & Err.Number
    Next
    Err.Clear: AppActivate "": Console.WriteLine Err.Number
    Err.Clear: AppActivate Null: Console.WriteLine Err.Number
    Err.Clear: AppActivate "no window has this title, surely": Console.WriteLine Err.Number
    Err.Clear: AppActivate 4: Console.WriteLine Err.Number
    If Command$ = "never" Then MsgBox "x": InputBox "x"
End Sub
