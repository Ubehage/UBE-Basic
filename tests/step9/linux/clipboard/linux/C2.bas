Attribute VB_Name = "C2"
Option Explicit
Option Console
Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Private Say As New Console
Private mStop As Long
Private mCount As Long
' C2 busy ms | line | threads n | many n : the program's own threads have nothing to do with the answers
Private Sub Spin()
    Dim s As String, i As Long
    Do While mStop = 0
        s = "": For i = 1 To 200: s = s & ChrW$(65 + i Mod 26): Next
        AtomicAdd mCount, 1
    Loop
End Sub
Private Function Writes(ByVal n As Long, ByVal k As Long) As Long
    Dim i As Long, s As String
    On Error Resume Next
    For i = 1 To n
        If i Mod 3 = 0 Then Clipboard.SetText "t" & k & "." & i & String$(1000, "z") Else s = Clipboard.GetText: If s <> "" Then If Len(s) < 1003 Or Right$(s, 3) <> "zzz" Then Writes = Writes + 1
        If Err.Number <> 0 Then Writes = Writes + 1000: Err.Clear
    Next
End Function
Sub Main()
    Dim a() As String, t As Double, i As Long, s As String, th(1 To 6) As Thread, x As Double, bad As Long
    Say.Show
    a = Split(Command$ & "  ", " ")
    Select Case a(0)
    Case "busy"
        Clipboard.Clear: Clipboard.SetText "from a busy program"
        t = Timer: Do While Timer - t < CDbl(a(1)) / 1000: x = Sqr(x + 1): Loop
        Say.WriteLine "busy done"
    Case "line"
        Clipboard.Clear: Clipboard.SetText "from a waiting program"
        s = Say.ReadLine(): Say.WriteLine "line [" & s & "]"
    Case "threads"
        Clipboard.Clear
        For i = 5 To 6: Set th(i) = CallNew Spin(): Next
        For i = 1 To 4: Set th(i) = CallNew Writes(CLng(a(1)), i): Next
        For i = 1 To 4: th(i).Wait: bad = bad + th(i).Result: Next
        mStop = 1: Say.WriteLine "threads: wrong " & bad & ", " & mCount & " rounds beside, " & Format$(Timer - t, "0.0")
    Case "many"
        For i = 1 To CLng(a(1))
            Clipboard.SetText "n" & i
            If Clipboard.GetText <> "n" & i Then bad = bad + 1
        Next
        Say.WriteLine "many: wrong " & bad
    End Select
End Sub
