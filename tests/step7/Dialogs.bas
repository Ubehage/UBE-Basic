Attribute VB_Name = "Tests"
' MsgBox and InputBox: the measuring program of vb6-lang/measure/m46-dialogs in 64 bits, so its report can be laid beside VB6's.
' It closes its boxes itself. Run it where nobody works: it takes the focus.
Option Explicit

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare Function EnumThreadWindows Lib "user32" (ByVal dwThreadId As Long, ByVal lpfn As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function EnumChildWindows Lib "user32" (ByVal hWndParent As LongPtr, ByVal lpfn As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As LongPtr, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal s As LongPtr, ByVal n As Long) As Long
Private Declare Function SetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal s As LongPtr) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function GetDlgItem Lib "user32" (ByVal hDlg As LongPtr, ByVal id As Long) As LongPtr
Private Declare Function GetDlgCtrlID Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetFocus Lib "user32" () As LongPtr
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByVal r As LongPtr) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal i As Long) As Long

Private Const WM_KEYDOWN = &H100, WM_KEYUP = &H101, WM_COMMAND = &H111, WM_SYSCOMMAND = &H112
Private Const SC_CLOSE = &HF060&, DM_GETDEFID = &H400, VK_ESCAPE = &H1B, VK_RETURN = &HD
Private Const EM_GETLIMITTEXT = &HD5, EM_GETSEL = &HB0

' What the timer does: 1 = Esc key, 2 = Enter key, 3 = close box (SC_CLOSE), 4 = command CmdId
Private Action As Long, CmdId As Long, HoldTicks As Long, SetEdit As Boolean, EditText As String
Private Tick As Long, Dlg As Long, Info As String, Children As String, Done As Long, Layout As Boolean
Private DlgRect As RECT, EditFound As LongPtr

Private Function ClassOf(ByVal h As LongPtr) As String
    Dim s As String, n As Long
    s = String$(256, 0)
    n = GetClassNameW(h, StrPtr(s), 256)
    ClassOf = Left$(s, n)
End Function

Private Function TextOf(ByVal h As LongPtr) As String
    Dim s As String, n As Long
    s = String$(2048, 0)
    n = GetWindowTextW(h, StrPtr(s), 2048)
    TextOf = Left$(s, n)
End Function

Public Function EnumProc(ByVal h As LongPtr, ByVal lParam As LongPtr) As Long
    If IsWindowVisible(h) <> 0 And ClassOf(h) = "#32770" Then
        Dlg = h
        EnumProc = 0
    Else
        EnumProc = 1
    End If
End Function

Public Function ChildProc(ByVal h As LongPtr, ByVal lParam As LongPtr) As Long
    Dim r As RECT, c As String, t As String
    c = ClassOf(h)
    t = TextOf(h)
    If Len(t) > 40 Then t = Left$(t, 40) & "...(" & Len(t) & ")"
    Children = Children & " [" & c & " id " & GetDlgCtrlID(h) & " """ & t & """"
    If Layout Then
        GetWindowRect h, VarPtr(r)
        Children = Children & " px " & (r.Left - DlgRect.Left) & "," & (r.Top - DlgRect.Top) & " size " & _
            (r.Right - r.Left) & "x" & (r.Bottom - r.Top)
        If c = "Edit" Then Children = Children & " limit " & SendMessageW(h, EM_GETLIMITTEXT, 0, 0)
    End If
    Children = Children & "]"
    ChildProc = 1
End Function

Public Sub TimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    Dim f As LongPtr, e As LongPtr
    Tick = Tick + 1
    Dlg = 0
    EnumThreadWindows GetCurrentThreadId(), AddressOf EnumProc, 0
    If Dlg = 0 Then Exit Sub
    If Done = 0 Then
        Done = 1
        GetWindowRect Dlg, VarPtr(DlgRect)
        Children = ""
        EnumChildWindows Dlg, AddressOf ChildProc, 0
        f = GetFocus()
        Info = "title """ & TextOf(Dlg) & """, DM_GETDEFID " & (SendMessageW(Dlg, DM_GETDEFID, 0, 0) And &HFFFF&) & _
            ", focus id " & GetDlgCtrlID(f) & " (" & ClassOf(f) & ")"
        If Layout Then
            Info = Info & ", dialog px " & DlgRect.Left & "," & DlgRect.Top & " size " & _
                (DlgRect.Right - DlgRect.Left) & "x" & (DlgRect.Bottom - DlgRect.Top)
        End If
        Info = Info & ", children:" & Children
        If SetEdit Then
            e = GetDlgItem(Dlg, 4900)
            If e = 0 Then
                ' find the edit control by class
                e = FindEdit(Dlg)
            End If
            SetWindowTextW e, StrPtr(EditText)
            Info = Info & ", edit set to " & Len(EditText) & " chars"
        End If
    End If
    If Tick < HoldTicks Then Exit Sub
    If Done = 1 Then
        Done = 2
        f = GetFocus()
        Select Case Action
        Case 1: PostMessageW f, WM_KEYDOWN, VK_ESCAPE, 0: PostMessageW f, WM_KEYUP, VK_ESCAPE, 0
        Case 2: PostMessageW f, WM_KEYDOWN, VK_RETURN, 0: PostMessageW f, WM_KEYUP, VK_RETURN, 0
        Case 3: PostMessageW Dlg, WM_SYSCOMMAND, SC_CLOSE, 0
        Case 4: PostMessageW Dlg, WM_COMMAND, CmdId, 0
        End Select
    ElseIf Done = 2 And Tick >= HoldTicks + 3 Then
        ' still open three ticks after the action: close it with the fallback command
        Done = 3
        Info = Info & ", STILL OPEN after the action; closed with command " & CmdId
        PostMessageW Dlg, WM_COMMAND, CmdId, 0
    End If
End Sub

Public Function EditProc(ByVal h As LongPtr, ByVal lParam As LongPtr) As Long
    If ClassOf(h) = "Edit" Then EditFound = h: EditProc = 0 Else EditProc = 1
End Function
Private Function FindEdit(ByVal d As LongPtr) As LongPtr
    EditFound = 0
    EnumChildWindows d, AddressOf EditProc, 0
    FindEdit = EditFound
End Function

Private Sub Arm(ByVal a As Long, ByVal cmd As Long, Optional ByVal hold As Long = 1, Optional ByVal lay As Boolean = False)
    Action = a: CmdId = cmd: HoldTicks = hold: Layout = lay
    Tick = 0: Done = 0: Info = "(no dialog seen)": SetEdit = False
End Sub

Private Function Box(ByVal Style As Long, ByVal a As Long, ByVal fallback As Long) As String
    Dim id As LongPtr, res As Long
    Arm a, fallback
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    res = MsgBox("Measuring run: this box closes itself.", Style)
    KillTimer 0, id
    Box = "returns " & res & "; " & Info
End Function

Sub Main()
    Dim id As LongPtr, s As String, res As Long
    OpenReport
    On Error Resume Next
    Note "Screen: " & GetSystemMetrics(0) & "x" & GetSystemMetrics(1)

    ' ---- held for screenshots: InputBox from about 0 to 3 s, MsgBox from 3 to 6 s ----
    Note "InputBox layout (held about 3 s for a screenshot), default position"
    Arm 4, 2, 12, True
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("Prompt line one of the measuring run, long enough to wrap onto a second line of the box.", "Title m46", "default text")
    KillTimer 0, id
    Note "InputBox(prompt, title, default) closed with IDCANCEL: Len " & Len(s) & ", StrPtr = 0: " & (StrPtr(s) = 0) & "; " & Info

    Note "MsgBox vbYesNoCancel + vbExclamation (held about 3 s for a screenshot)"
    Arm 4, 6, 12, True
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    res = MsgBox("Measuring run: this box closes itself.", vbYesNoCancel + vbExclamation, "MsgBox m46")
    KillTimer 0, id
    Note "returns " & res & "; " & Info

    Note "Esc, Enter and the close box"
    Note "vbOKOnly, Esc: " & Box(vbOKOnly, 1, 1)
    Note "vbYesNoCancel, Esc: " & Box(vbYesNoCancel, 1, 2)
    Note "vbYesNo, Esc: " & Box(vbYesNo, 1, 7)
    Note "vbYesNo, close box: " & Box(vbYesNo, 3, 7)
    Note "vbAbortRetryIgnore, Esc: " & Box(vbAbortRetryIgnore, 1, 3)
    Note "vbAbortRetryIgnore, close box: " & Box(vbAbortRetryIgnore, 3, 3)
    Note "vbRetryCancel, Esc: " & Box(vbRetryCancel, 1, 2)
    Note "vbOKCancel, close box: " & Box(vbOKCancel, 3, 1)

    Note "Default buttons (Enter)"
    Note "vbYesNoCancel + vbDefaultButton2, Enter: " & Box(vbYesNoCancel + vbDefaultButton2, 2, 2)
    Note "vbYesNoCancel + vbDefaultButton3, Enter: " & Box(vbYesNoCancel + vbDefaultButton3, 2, 2)
    Note "vbYesNoCancel + vbDefaultButton4, Enter: " & Box(vbYesNoCancel + vbDefaultButton4, 2, 2)
    Note "vbYesNo + vbDefaultButton3, Enter: " & Box(vbYesNo + vbDefaultButton3, 2, 7)
    Note "vbOKOnly + vbDefaultButton2, Enter: " & Box(vbOKOnly + vbDefaultButton2, 2, 1)
    Note "vbAbortRetryIgnore + vbDefaultButton4, Enter: " & Box(vbAbortRetryIgnore + vbDefaultButton4, 2, 3)

    Note "Invalid Buttons values"
    Note "Buttons 6 (style > 5), Enter: " & Box(6, 2, 1)
    Note "Buttons &H50 (icon > &H40), Enter: " & Box(&H50 + vbYesNo, 2, 1)
    Note "Buttons &H400 (default > &H300), Enter: " & Box(&H400 + vbYesNo, 2, 1)

    Note "InputBox results"
    Arm 4, 1
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", "")
    KillTimer 0, id
    Note "empty box, OK: Len " & Len(s) & ", StrPtr = 0: " & (StrPtr(s) = 0) & "; " & Info

    Arm 1, 2
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", "abc")
    KillTimer 0, id
    Note "Esc: Len " & Len(s) & ", StrPtr = 0: " & (StrPtr(s) = 0) & "; " & Info

    Arm 3, 2
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", "abc")
    KillTimer 0, id
    Note "close box: Len " & Len(s) & ", StrPtr = 0: " & (StrPtr(s) = 0) & "; " & Info

    Arm 2, 1
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", "abc")
    KillTimer 0, id
    Note "Enter: """ & s & """; " & Info

    Arm 4, 1
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", String$(255, "y"))
    KillTimer 0, id
    Note "Default of 255 characters, OK: Len " & Len(s) & "; " & Info

    Arm 4, 1
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", String$(300, "x"))
    KillTimer 0, id
    Note "Default of 300 characters, OK: Len " & Len(s) & "; " & Info

    Arm 4, 1
    SetEdit = True: EditText = String$(255, "z")
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", "")
    KillTimer 0, id
    Note "edit text set to 255 characters, OK: Len " & Len(s) & "; " & Info

    Arm 4, 1
    SetEdit = True: EditText = String$(254, "w")
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", "")
    KillTimer 0, id
    Note "edit text set to 254 characters, OK: Len " & Len(s) & "; " & Info

    Arm 4, 2, 1, True
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p", "t", "d", 1500, 3000)
    KillTimer 0, id
    Note "InputBox at XPos 1500, YPos 3000: " & Info

    Arm 4, 2, 1, True
    id = SetTimer(0, 0, 250, AddressOf TimerProc)
    s = InputBox("p")
    KillTimer 0, id
    Note "InputBox(""p"") default title and position: " & Info

    CloseReport
End Sub
