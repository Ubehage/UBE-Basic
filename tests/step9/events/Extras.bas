Attribute VB_Name = "Extras1"
' Hot keys, the extra keys of a keyboard, data from another program. The program starts itself for the other one. Only in a virtual machine.
Option Explicit

Public Lock1 As New Mutex
Public Told As String
Public IsOver As Boolean
Public Wish As String
Public MX As Long, MY As Long

Sub Main()
    Dim t As Thread, a() As String, d() As Byte, i As Long, s As New SysInfo, n As Long
    If Command$ <> "" Then
        a = Split(Command$, " ")
        If a(0) = "hold" Then
            ' (another program that has a key)
            Load FExtra
            Open "held.txt" For Output As #1
            Print #1, FExtra.Sys.AddHotKey(vbKeyF8, vbCtrlMask)
            Close #1
            Pump 2500
            Unload FExtra
            Exit Sub
        End If
        n = Val(a(1))
        If n > 0 Then
            ReDim d(0 To n - 1)
            For i = 0 To n - 1: d(i) = i Mod 251: Next
        End If
        If a(0) = "title" Then i = s.SendData("Extra events", -5, d) Else i = s.SendData(CLngPtr(a(0)), n * 10000000000^, d)
        Open "sent.txt" For Output As #1
        Print #1, CBool(i)
        Close #1
        Exit Sub
    End If
    Console.Show
    FExtra.Show
    Pump 700
    MX = FExtra.Left \ 15 + 100: MY = FExtra.Top \ 15 + 100
    Set t = CallNew Drive
    Do Until IsOver
        DoEvents
        If Wish <> "" Then DoWish
        Pause 5
    Loop
    t.Wait
    Unload FExtra
End Sub

Private Sub DoWish()
    Dim w As String, d(0 To 2) As Byte
    w = Wish
    Select Case w
    Case "add": Ev "added " & FExtra.Sys.AddHotKey(vbKeyF9, vbCtrlMask) & " " & FExtra.Sys.AddHotKey(vbKeyK, vbCtrlMask Or vbShiftMask)
    Case "remove": FExtra.Sys.RemoveHotKey vbKeyF9, vbCtrlMask
    Case "taken": Ev "added " & FExtra.Sys.AddHotKey(vbKeyF8, vbCtrlMask)
    Case "here": d(1) = 7: Ev "sent " & FExtra.Sys.SendData(FExtra.hWnd, 1, d)
    Case "nobody": Ev "sent " & FExtra.Sys.SendData("No such window", 1, d) & " " & FExtra.Sys.SendData(123456, 1, d)
    Case "min": FExtra.WindowState = vbMinimized
    Case "normal": FExtra.WindowState = vbNormal
    Case Else: Shell "./" & App.EXEName & " " & w, vbNormalFocus
    End Select
    Wish = ""
End Sub

Public Sub Pump(ByVal ms As Long)
    Dim t As Double
    t = Timer
    Do
        DoEvents
        Pause 5
    Loop While (Timer - t) * 1000 < ms
End Sub

Public Sub Ev(ByVal What As String)
    SyncLock Lock1
        Told = Told & " " & What
    End SyncLock
End Sub

Private Sub Tell(ByVal What As String, Optional ByVal Wait1 As Long = 300)
    Pause Wait1
    SyncLock Lock1
        Console.WriteLine What & ":" & Told
        Told = ""
    End SyncLock
End Sub

Private Sub Want(ByVal What As String)
    Wish = What
    Do Until Wish = "": Pause 5: Loop
End Sub

Private Sub Send(ByVal What As String)
    Dim s As String
    If Dir$("sent.txt") <> "" Then Kill "sent.txt"
    Want What
    Do While Dir$("sent.txt") = "": Pause 50: Loop
    Pause 200
    Open "sent.txt" For Input As #2
    Line Input #2, s
    Close #2
    Tell "sent " & Left$(What, 5) & ", " & s
End Sub

Private Sub Drive()
    ClickAt 1, MX, MY: Pause 200: Told = ""
    Want "add": Tell "two hot keys"
    KeyPress vbKeyF9, 17: Tell "Ctrl+F9"
    KeyPress vbKeyF9: Tell "F9"
    KeyDown 17, True: KeyPress vbKeyK, 16: KeyDown 17, False: Tell "Ctrl+Shift+K"
    Want "min": Pause 700: Told = ""
    KeyPress vbKeyF9, 17: Tell "Ctrl+F9, minimized"
    Want "normal": Pause 700: ClickAt 1, MX, MY: Pause 200: Told = ""
    Want "remove"
    KeyPress vbKeyF9, 17: Tell "Ctrl+F9, removed"
    If Dir$("held.txt") <> "" Then Kill "held.txt"
    Want "hold"
    Do While Dir$("held.txt") = "": Pause 50: Loop
    Want "taken": Tell "Ctrl+F8, which another program has"
    Pause 3500: Want "taken": Tell "Ctrl+F8, which it had"
    ClickAt 1, MX, MY: Pause 200: Told = ""
    KeyPress 166: Tell "the key back"
    KeyPress 168: Tell "the key refresh, handled"
    ClickAt 8, MX, MY: Tell "the side button back"
    Want "here": Tell "data from this program"
    Want "nobody": Tell "data for nobody"
    Send FExtra.hWnd & " 5"
    Send FExtra.hWnd & " 0"
    Send FExtra.hWnd & " 1000000"
    Send "title 10"
    IsOver = True
End Sub
