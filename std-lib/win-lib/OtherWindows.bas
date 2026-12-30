Attribute VB_Name = "OtherWindows"
' What the library does with the windows of other programs: AppActivate, the bytes and the help topics that SysInfo and the forms send there. Programs do
' not see these procedures (Internal=), Desktop.bas has the ones they call.
Option Explicit

Private Declare Function WinHelpW Lib "user32" (ByVal hWndMain As LongPtr, ByVal lpszHelp As LongPtr, ByVal uCommand As Long, _
    ByVal dwData As LongPtr) As Long
Private Declare Function HtmlHelpW Lib "hhctrl.ocx" (ByVal hwndCaller As LongPtr, ByVal pszFile As LongPtr, ByVal uCommand As Long, _
    ByVal dwData As LongPtr) As LongPtr
Private Declare Function GetWindowTextLengthW Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByVal lpdwResult As LongPtr) As LongPtr
Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal lpdwProcessId As LongPtr) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function IsHungAppWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function AttachThreadInput Lib "user32" (ByVal idAttach As Long, ByVal idAttachTo As Long, ByVal fAttach As Long) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

' Opens a help file at a topic, by the kind of the file. Pops: in a small window, where the kind has that.
Public Sub ShowHelp(ByVal Owner As LongLong, ByVal File As String, ByVal Context As LongLong, Optional ByVal Pops As Boolean)
    Dim id As LongLong, rc As Long
    If File = "" Then Exit Sub
    If EndsIn(File, ".hlp") Then
        rc = WinHelpW(Owner, StrPtr(File), IIf(Pops, 8, 1), Context)       ' HELP_CONTEXTPOPUP, HELP_CONTEXT
    Else
        ' one window, which shows the next topic too and ends with the program. No owner: it would stay in front of its owner.
        HtmlHelpW 0, StrPtr(File), IIf(Context = 0, 0, 15), Context        ' HH_DISPLAY_TOPIC (the first page), HH_HELP_CONTEXT
    End If
End Sub

Private Const MOST_WINDOWS As LongLong = 65536     ' a desktop holds fewer

' Gives the focus to the window with this title (else the first that starts with it, else the first that ends with it), or to a
' window of the process with this number, as Shell gives it.
Public Sub GoToWindow(Title As Variant, Optional Wait As Variant)
    Dim list As WindowList, w As LongLong, name As String, id As Long, k As LongLong, doWait As Boolean
    If Not IsMissing(Wait) Then doWait = Wait
    WindowWanted Title, name, id
    ListWindows list, name <> ""
    w = list.Items(FindWindow(list, name, id))
    ' a window that is hidden or waits for its dialog: the one it owns that can be used
    k = 0
    Do While Not IsUsable(w)
        If k >= list.Count Then RaiseNumber 5
        If GetWindow(list.Items(k), 4) = w Then w = list.Items(k): k = 0 Else k = k + 1        ' GW_OWNER
    Loop
    If doWait Then WaitForFocus list
    Activate w
End Sub

Private Sub ListWindows(ByRef List As WindowList, ByVal ByTitle As Boolean)
    Dim rc As Long, k As LongLong
    ReDim List.Items(0 To MOST_WINDOWS - 1)
    List.Data = VarPtr(List.Items(0))
    rc = EnumWindows(AddressOf WindowFound, VarPtr(List))
    If List.Count = 0 Then RaiseNumber 5
    ReDim List.Titles(0 To List.Count - 1), List.Ids(0 To List.Count - 1), List.Usable(0 To List.Count - 1)
    For k = 0 To List.Count - 1
        If ByTitle Then List.Titles(k) = UCase$(TitleOf(List.Items(k))) Else List.Ids(k) = ProcessOf(List.Items(k))
        List.Usable(k) = IsUsable(List.Items(k))
    Next
End Sub

' The window that AppActivate would find by this title, 0 for none.
Public Function WindowNamed(ByVal Title As String) As LongLong
    Dim list As WindowList
    If Title = "" Then Exit Function
    On Error GoTo Done
    ListWindows list, True
    WindowNamed = list.Items(FindWindow(list, UCase$(Title), 0))
Done:
End Function

' WM_COPYDATA to a window: waits until it has it, unless it hangs. False: it does not want it.
Public Function SendBytes(ByVal Window As LongLong, ByVal ID As LongLong, ByVal Address As LongLong, ByVal Bytes As Long) As Boolean
    Dim c(0 To 2) As LongLong, r As LongLong
    c(0) = ID: c(1) = Bytes: c(2) = Address
    If SendMessageTimeoutW(Window, 74, 0, VarPtr(c(0)), 10, 5000, VarPtr(r)) = 0 Then Exit Function      ' SMTO_ABORTIFHUNG, SMTO_NOTIMEOUTIFNOTHUNG
    SendBytes = (r <> 0)
End Function

' What WM_COPYDATA had is read.
Public Sub DataTaken(ByVal W As LongLong, ByVal L As LongLong)
End Sub

Private Function WindowFound(ByVal hWnd As LongPtr, ByVal At As LongPtr) As Long
    Dim n As LongLong
    n = MemLongLong(At)
    If n = MOST_WINDOWS Then Exit Function
    MemLongLong(MemLongLong(At + 8) + n * 8) = hWnd
    MemLongLong(At) = n + 1
    WindowFound = 1
End Function

' Another program's window gets the focus when this program closes the one that has it. (Windows gives it to the owner by itself, but not
' once the help of HtmlHelp was open: that leaves hidden windows in this process.)
Public Sub HandBack(ByVal hWnd As LongLong)
    Dim rc As Long
    If ProcessOf(GetForegroundWindow()) = GetCurrentProcessId() Then rc = SetForegroundWindow(hWnd)
End Sub

Private Function TitleOf(ByVal hWnd As LongLong) As String
    Dim n As LongLong, s As LongLong
    n = GetWindowTextLengthW(hWnd)
    If n = 0 Then Exit Function
    s = StrAlloc(n * 2)
    n = GetWindowTextW(hWnd, s, n + 1)
    TitleOf = Left$(StrTake(s), n)
End Function

Private Function ProcessOf(ByVal hWnd As LongLong) As Long
    Dim t As Long
    t = GetWindowThreadProcessId(hWnd, VarPtr(ProcessOf))
End Function

Private Function IsUsable(ByVal hWnd As LongLong) As Boolean
    IsUsable = (IsWindowVisible(hWnd) <> 0 And IsWindowEnabled(hWnd) <> 0)
End Function

' Waits until this program has the focus; not when it has no window that could get it.
Private Sub WaitForFocus(ByRef List As WindowList)
    Dim k As LongLong, me_ As Long, isThere As Boolean
    me_ = GetCurrentProcessId()
    For k = 0 To List.Count - 1
        If IsUsable(List.Items(k)) Then isThere = isThere Or ProcessOf(List.Items(k)) = me_
    Next
    If Not isThere Then Exit Sub
    Do While ProcessOf(GetForegroundWindow()) <> me_
        SysDoEvents
        k = 0
        If SysWaitWhile(VarPtr(k), 0, 10) Then Exit Do
    Loop
End Sub

' Windows lets the thread that has the input give the focus away: joined to it, this one may too. Not when that thread takes no
' messages now (it is busy, or stopped by a debugger): joined to it, this one would wait with it.
Private Sub Activate(ByVal hWnd As LongLong)
    Dim here As Long, front As Long, w As LongLong, rc As LongLong, r As LongLong, isJoined As Boolean
    here = GetCurrentThreadId()
    w = GetForegroundWindow()
    front = GetWindowThreadProcessId(w, 0)
    If front <> 0 And front <> here And IsHungAppWindow(hWnd) = 0 Then
        If SendMessageTimeoutW(w, 0, 0, 0, 2, 300, VarPtr(r)) <> 0 Then isJoined = (AttachThreadInput(here, front, 1) <> 0)     ' WM_NULL, SMTO_ABORTIFHUNG
    End If
    rc = SetForegroundWindow(hWnd)
    If isJoined Then rc = AttachThreadInput(here, front, 0)
End Sub
