Attribute VB_Name = "TwinMain"
' Forms on several threads (ThreadPerObject), each with two controls of UbeDials.ocx, which has its module variables once per thread. Writes Twin.txt: "0 wrong".
Option Explicit
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetGuiResources Lib "user32" (ByVal hProcess As LongPtr, ByVal uiFlags As Long) As Long

Private Sub Say(ByVal S As String)
    Open App.Path & "\Twin.txt" For Append As #1
    Print #1, S
    Close #1
End Sub

' A form of this thread for Seconds; what was wrong.
Public Function Lane(ByVal K As Long, ByVal Turns As Long, ByVal Seconds As Single) As String
    Dim i As Long, t As Single, s As String, want As String
    On Error GoTo Failed
    FTwin.Caption = "Twin " & K
    FTwin.Move 300 + (K Mod 3) * 3600, 300 + (K \ 3) * 3300
    FTwin.Show
    For i = 1 To Turns: FTwin.Dial1.Turn K: Next
    FTwin.Dial2.Turn 5
    t = Timer
    Do While Timer >= t And Timer < t + Seconds: DoEvents: Loop
    s = FTwin.Dial1.Says & " " & FTwin.Dial2.Says & " " & FTwin.Heard & " " & FTwin.Astray & " " & (FTwin.Dial1.Thread = App.ThreadID)
    want = "2/1/" & Turns + 1 & "/dial1/True 2/1/" & Turns + 1 & "/dial2/True " & K * Turns & " 0 True"
    If s <> want Then Lane = K & ": " & s & ", not " & want & vbCrLf
    Unload FTwin
    Exit Function
Failed:
    Lane = K & ": error " & Err.Number & " " & Err.Description & vbCrLf
End Function

Private Function Handles() As Long
    Handles = GetGuiResources(GetCurrentProcess(), 0) + GetGuiResources(GetCurrentProcess(), 1)
End Function

Sub Main()
    Dim t(1 To 5) As Thread, k As Long, r As Long, s As String, had As Long, now_ As Long
    On Error Resume Next
    Kill App.Path & "\Twin.txt"
    On Error GoTo 0
    For k = 1 To 5: Set t(k) = CallNew Lane(k, 10 * k, 4): Next
    s = Lane(0, 7, 4)
    For k = 1 To 5: t(k).Wait: s = s & t(k).Result: Next
    Say "together: " & IIf(s = "", "0 wrong", s): s = ""
    For r = 1 To 40
        For k = 1 To 3: Set t(k) = CallNew Lane(k, 2, 0.3): Next
        For k = 1 To 3: t(k).Wait: s = s & t(k).Result: Next
        If r = 10 Then had = Handles()
    Next
    now_ = Handles()
    Say "120 threads: " & IIf(s = "", "0 wrong", s) & ", handles " & had & " " & now_
End Sub
