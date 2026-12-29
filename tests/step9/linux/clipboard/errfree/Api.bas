Attribute VB_Name = "Api"
Option Explicit
' As the Api.bas of the Windows tests: a second copy of the program ("drive") moves the mouse. Here it does that with XTest.
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal d As LongPtr, ByVal n As Long) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Public Where As Form
Private OrgX As Long, OrgY As Long, Dp As LongPtr
Private Told As String, Shots As Long, Steps As String, Waits As Long

Public Sub Sleep(ByVal ms As Long)
    usleep ms * 1000
End Sub

Public Sub Ev(ByVal E As String)
    Told = Told & " " & E
End Sub

Public Function Taken() As String
    Taken = Told
    Told = ""
End Function

Public Sub Got(ByVal What As String)
    Note What & " |" & Told
    Told = ""
End Sub

Public Sub Pump(ByVal ms As Long)
    Dim t As Double
    t = Timer
    Do
        DoEvents
        Sleep 5
    Loop While (Timer - t) * 1000 < ms
End Sub

' Where the inside of a form is on the screen.
Public Sub InsideOf(ByVal F As Form, X As Long, Y As Long)
    Dim b As Single
    b = (F.Width - F.ScaleWidth) / 2
    X = (F.Left + b) / Screen.TwipsPerPixelX
    Y = (F.Top + F.Height - F.ScaleHeight - b) / Screen.TwipsPerPixelY
End Sub

Public Sub Prepare(ByVal What As String)
    Dim x As Long, y As Long, n As Integer
    InsideOf Where, x, y
    n = FreeFile
    Open App.Path & "/steps.tmp" For Output As #n
    Print #n, x
    Print #n, y
    Print #n, What
    Close #n
    Name App.Path & "/steps.tmp" As App.Path & "/steps.txt"
End Sub

Public Sub Finish(ByVal Name As String)
    Do While Dir$(App.Path & "/steps.txt") <> ""
        DoEvents
        Sleep 5
    Loop
    Pump 150
    Got Name
    Pump 300
End Sub

Public Sub Drive()
    Dim t As Double, n As Integer, s As String, x As String, y As String
    Dp = XOpenDisplay(0)
    t = Timer
    Do While Timer - t < 30
        Sleep 20
        If Dir$(App.Path & "/steps.txt") <> "" Then
            n = FreeFile
            Open App.Path & "/steps.txt" For Input As #n
            Line Input #n, x
            Line Input #n, y
            Line Input #n, s
            Close #n
            OrgX = Val(x): OrgY = Val(y)
            Steps = s
            Do While Steps <> ""
                NextStep
                XSync Dp, 0
                Sleep 60
            Loop
            Kill App.Path & "/steps.txt"
            If s = "end" Then Exit Do
            t = Timer
        End If
    Loop
End Sub

Public Sub Play(ByVal What As String, ByVal Name As String)
    Prepare What
    Finish Name
End Sub

Private Function KeyOf(ByVal vk As Long) As Long
    Select Case vk
    Case 16: KeyOf = 50
    Case 17: KeyOf = 37
    Case 27: KeyOf = 9
    End Select
End Function

Public Sub NextStep()
    Dim s As String, p As Long, x As Long, y As Long, v As Long
    If Waits > 0 Then Waits = Waits - 1: Exit Sub
    p = InStr(Steps & ",", ",")
    s = Trim$(Left$(Steps, p - 1))
    Steps = Mid$(Steps, p + 1)
    v = Val(Mid$(s, 2))
    Select Case Left$(s, 1)
    Case "d": XTestFakeButtonEvent Dp, 1, 1, 0
    Case "u": XTestFakeButtonEvent Dp, 1, 0, 0
    Case "r": XTestFakeButtonEvent Dp, 3, 1, 0
    Case "t": XTestFakeButtonEvent Dp, 3, 0, 0
    Case "w": Waits = v
    Case "s"
        Shots = Shots + 1
        Shell "python3 /tmp/clip/shot.py " & App.Path & "/" & App.EXEName & Format$(Shots, "00") & ".png " & OrgX - 20 & " " & OrgY - 60 & " 780 540"
        Sleep 700
    Case "k"
        XTestFakeKeyEvent Dp, KeyOf(v), 1, 0
        XTestFakeKeyEvent Dp, KeyOf(v), 0, 0
    Case "h": XTestFakeKeyEvent Dp, KeyOf(v), 1, 0
    Case "l": XTestFakeKeyEvent Dp, KeyOf(v), 0, 0
    Case "e"
    Case Else
        x = Val(Left$(s, InStr(s, " ") - 1)): y = Val(Mid$(s, InStr(s, " ")))
        XTestFakeMotionEvent Dp, -1, x + OrgX, y + OrgY, 0
    End Select
End Sub
