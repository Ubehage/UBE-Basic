Attribute VB_Name = "Threads"
Option Console
Dim mBad As Long

Function Named(ByVal Which As String) As Printer
    Dim p As Printer
    For Each p In Printers
        If p.DeviceName = Which Then Set Named = p
    Next
End Function

Function Work(ByVal Nr As Long) As Long
    Dim p As Printer, i As Long, k As Long
    On Error GoTo Failed
    For k = 1 To 5
        Set p = Named("ube_raw")
        For i = 1 To 20
            p.FontName = IIf(Nr = 1, "Arial", "Times New Roman"): p.FontSize = 10 + i
            p.Print "thread " & Nr & " document " & k & " page " & i & " abcdefghijklmnopqrstuvwxyz"
            p.Circle (3000, 3000), 1000
            If i < 20 Then p.NewPage
        Next
        p.EndDoc
    Next
    Exit Function
Failed:
    mBad = mBad + 1
    Console.WriteLine "thread " & Nr & ": " & Err.Number & " " & Err.Description
End Function

Function Memory() As String
    Dim s As String
    Open "/proc/self/status" For Input As #1
    Do Until EOF(1)
        Line Input #1, s
        If Left$(s, 6) = "VmRSS:" Then Memory = Trim$(Mid$(s, 7))
    Loop
    Close #1
End Function

Sub Main()
    Dim t(1 To 4) As Thread, i As Long, k As Long, m As Double
    Console.Show
    If Command$ = "" Then
        m = Timer
        For i = 1 To 4: Set t(i) = CallNew Work(i): Next
        For i = 1 To 4: t(i).Wait: Next
        Console.WriteLine "threads done, failures " & mBad & ", " & Format$(Timer - m, "0.00") & " s"
    Else
        Set Printer = Named("ube_raw")
        For i = 1 To Val(Command$)
            For k = 1 To 60: Printer.Print "Page " & i & " line " & k & " The quick brown fox jumps over the lazy dog 0123456789": Next
            Printer.PaintPicture LoadPicture("rgb24.bmp"), 5000, 5000, 4000, 4000
            If i Mod (Val(Command$) \ 5) = 0 Then Console.WriteLine i & ": " & Memory()
            If i < Val(Command$) Then Printer.NewPage
        Next
        Console.WriteLine "open files: " & Dir$("/tmp/ube*")
        If Command$ Like "*x" Then Do: DoEvents: Loop
        Printer.EndDoc
        Console.WriteLine "sent " & Memory()
    End If
End Sub
