Attribute VB_Name = "ErrObj"
Option Explicit
' Err as VB6's ErrObject, and default members of classes.

Sub Main(): Console.Show
    TestDefaultErr
    TestErrMembers
    TestErrObject
    TestDefaults
    TestTerminateKeeps
    TestThreads
End Sub

Sub TestDefaultErr()
    Dim n As Long
    On Error Resume Next
    Error 11
    n = Err
    Console.WriteLine "n = Err: " & n & ", text: " & Err & ", plus one: " & (Err + 1)
    If Err Then Console.WriteLine "If Err: true"
    Err = 6
    Console.WriteLine "Err = 6: " & Err.Number & " " & Err.Description
    Err = 0
    Console.WriteLine "Err = 0: " & Err.Number & " [" & Err.Description & "]"
    If Not Err Then Console.WriteLine "If Not Err: true"
End Sub

Sub TestErrMembers()
    On Error Resume Next
    Err.Clear
    Err.Source = "MySource"
    Err.Description = "MyText"
    Err.HelpContext = 7
    Err.HelpFile = "my.hlp"
    Err.Raise 1000
    Console.WriteLine "raise keeps: " & Err.Number & " / " & Err.Source & " / " & Err.Description & " / " & _
        Err.HelpFile & " / " & Err.HelpContext
    Err.Raise 1001, "S2", "D2", "h2.hlp", 8
    Console.WriteLine "raise all: " & Err.Number & " / " & Err.Source & " / " & Err.Description & " / " & _
        Err.HelpFile & " / " & Err.HelpContext
    Err.Clear
    Console.WriteLine "clear: " & Err.Number & " [" & Err.Source & "] [" & Err.Description & "] [" & _
        Err.HelpFile & "] " & Err.HelpContext & " " & Err.LastDllError
    Err.Number = 70000
    Console.WriteLine "Number = 70000: " & Err.Number & " " & Err.Description
    Err.Clear
    Err.Raise 0
    Console.WriteLine "Raise 0: " & Err.Number
    Err.Clear
    Err.Number = -5
    Console.WriteLine "Number = -5: " & Err.Number
    Err.Clear
End Sub

Sub TestErrObject()
    Dim e As ErrObject
    Set e = Err
    Console.WriteLine "e Is Err: " & (e Is Err) & ", TypeOf: " & (TypeOf Err Is ErrObject)
    On Error Resume Next
    Error 9
    Console.WriteLine "through e: " & e.Number & " " & e.Description & " " & e
End Sub

Sub TestDefaults()
    Dim c As Cell, l As Label, n As Long, s As String
    Set c = New Cell
    c = 41
    c = c + 1
    n = c
    Console.WriteLine "cell: " & c & " n=" & n & " bigger: " & (c > 40) & " Value: " & c.Value
    Set l = New Label
    l = "hello"
    s = l
    Console.WriteLine "label: " & l & " s=" & s
    Console.WriteLine l
End Sub

Sub TestTerminateKeeps()
    Dim l As Label
    On Error Resume Next
    Err.Raise 1234, "Outer", "outer text", "outer.hlp", 5
    Set l = New Label
    Set l = Nothing
    Console.WriteLine "after terminate: " & Err.Number & " / " & Err.Source & " / " & Err.Description & " / " & _
        Err.HelpFile & " / " & Err.HelpContext
    Err.Clear
End Sub

' Each thread has its own error.
Sub TestThreads()
    Dim i As Long
    For i = 1 To 8
        CallNew ErrWorker(i)
    Next
End Sub

Sub ErrWorker(ByVal Id As Long)
    Dim i As Long, wrong As Long
    On Error Resume Next
    For i = 1 To 100000
        Err.Raise 1000 + Id, "w" & Id
        If Err.Number <> 1000 + Id Or Err <> 1000 + Id Or Err.Source <> "w" & Id Then wrong = wrong + 1
        Err.Clear
        If Err <> 0 Then wrong = wrong + 1
    Next
    Console.WriteLine "err worker " & Id & ": " & wrong & " wrong"
End Sub
