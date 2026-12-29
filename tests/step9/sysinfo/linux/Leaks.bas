Attribute VB_Name = "Leaks"
' Makes a SysInfo with every event and lets go of it, 400 times on this thread and 50 times on others: descriptors and memory must not grow.
Option Explicit

Public Sub Note(ByVal Text As String)
End Sub

Sub Main()
    Dim i As Long, first As Long, t As Thread, w As Watcher
    Console.Show
    For i = 1 To 400
        Once
        If i = 20 Then first = Descriptors(): Console.WriteLine "after 20: " & first & " descriptors, " & Pages() & " pages"
    Next
    Console.WriteLine "after 400: " & Descriptors() & " descriptors, " & Pages() & " pages"
    For i = 1 To 50
        Set t = CallNew Once()
        t.Wait
    Next
    Console.WriteLine "after 50 threads: " & Descriptors() & " descriptors, " & Pages() & " pages"
    Set w = New Watcher
    Set w.S = New SysInfo
    DoEvents
    Console.WriteLine "with one: " & Descriptors() & " descriptors"
    Set w = Nothing
    Console.WriteLine IIf(Descriptors() = first, "good", "BAD")
End Sub

Private Sub Once()
    Dim w As Watcher
    Set w = New Watcher
    Set w.S = New SysInfo
    DoEvents
    Set w.S = Nothing
End Sub

Private Function Descriptors() As Long
    Dim s As String
    s = Dir$("/proc/self/fd/*", 7)
    Do While Len(s) > 0
        Descriptors = Descriptors + 1
        s = Dir$()
    Loop
End Function

Private Function Pages() As Long
    Dim s As String, f As Long
    f = FreeFile
    Open "/proc/self/statm" For Input As #f
    Line Input #f, s
    Close #f
    Pages = Val(Split(s, " ")(1))
End Function
