Attribute VB_Name = "Desktop"
' The functions of VB6's Interaction module that show boxes or act on other programs' windows (vb6-lang/14-interaction-info-errors.md):
' MsgBox, InputBox, AppActivate, SendKeys. DesktopData.bas has what is the same on every system.
Option Explicit

Private Declare Function MessageBoxIndirectW Lib "user32" (ByVal lpmbp As LongPtr) As Long
Private Declare Function GetActiveWindow Lib "user32" () As LongPtr
Private Declare Function WinHelpW Lib "user32" (ByVal hWndMain As LongPtr, ByVal lpszHelp As LongPtr, ByVal uCommand As Long, _
    ByVal dwData As LongPtr) As Long
Private Declare Function HtmlHelpW Lib "hhctrl.ocx" (ByVal hwndCaller As LongPtr, ByVal pszFile As LongPtr, ByVal uCommand As Long, _
    ByVal dwData As LongPtr) As LongPtr
Private Declare Function DialogBoxIndirectParamW Lib "user32" (ByVal hInstance As LongPtr, ByVal hDialogTemplate As LongPtr, _
    ByVal hWndParent As LongPtr, ByVal lpDialogFunc As LongPtr, ByVal dwInitParam As LongPtr) As LongPtr
Private Declare Function EndDialog Lib "user32" (ByVal hDlg As LongPtr, ByVal nResult As LongPtr) As Long
Private Declare Function GetDlgItem Lib "user32" (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long) As LongPtr
Private Declare Function SetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare Function GetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare Function SetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Private Declare Function GetWindowTextLengthW Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr) As LongPtr
Private Declare Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByVal lpdwResult As LongPtr) As LongPtr
Private Declare Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare Function SetFocus Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, _
    ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Private Declare Function SystemParametersInfoW Lib "user32" (ByVal uiAction As Long, ByVal uiParam As Long, ByVal pvParam As LongPtr, _
    ByVal fWinIni As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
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

Private Declare Function EnumThreadWindows Lib "user32" (ByVal dwThreadId As Long, ByVal lpfn As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function EnableWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal bEnable As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long

Private Const MB_HELP As Long = &H4000
Private Const MOST_HELD As Long = 250

' ---------------------------------------------------------------- help and shared things

' Opens a help file at a topic, by the kind of the file. Pops: in a small window, where the kind has that.
Public Sub ShowHelp(ByVal Owner As LongLong, ByVal File As String, ByVal Context As LongLong, Optional ByVal Pops As Boolean)
    Dim id As LongLong, rc As Long
    If File = "" Then Exit Sub
    If LCase$(Right$(File, 4)) = ".hlp" Then
        rc = WinHelpW(Owner, StrPtr(File), IIf(Pops, 8, 1), Context)       ' HELP_CONTEXTPOPUP, HELP_CONTEXT
    Else
        ' one window, which shows the next topic too and ends with the program. No owner: it would stay in front of its owner.
        HtmlHelpW 0, StrPtr(File), IIf(Context = 0, 0, 15), Context        ' HH_DISPLAY_TOPIC (the first page), HH_HELP_CONTEXT
    End If
End Sub

' ---------------------------------------------------------------- MsgBox

' What the Help button of an open box shows. Windows gives the button only a number of 32 bits, so the boxes are in a list.
Private Type HelpWanted
    File As String
    Topic As LongLong
    Owner As LongLong
    Id As LongLong
    NextBox As LongLong                            ' the address of the next one, or 0
End Type

Private BoxLock As LongLong                        ' guards Boxes and BoxCount
Private Boxes As LongLong
Private BoxCount As LongLong

Public Function MsgBox(Prompt As Variant, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional Title As Variant, _
    Optional HelpFile As Variant, Optional Context As Variant) As VbMsgBoxResult
    Dim text As String, caption As String, help As HelpWanted, p(0 To 9) As LongLong, held As LongLong
    text = Prompt
    Buttons = BoxStyle(Buttons)
    If IsMissing(Title) Then caption = AppTitle() Else caption = Title
    HelpArgs HelpFile, Context, help.File, help.Topic
    If ProjectUnattended <> 0 Then
        LogBox "MsgBox: " & IIf(IsMissing(Title), " ", caption) & ", " & text
        MsgBox = UnattendedAnswer(Buttons And 15)
        Exit Function
    End If
    help.Owner = GetActiveWindow()
    ' without an active window to disable: all the windows of this thread (MB_TASKMODAL)
    If help.Owner = 0 And (Buttons And &H3000) = 0 Then Buttons = Buttons Or &H2000
    p(0) = 80                                      ' MSGBOXPARAMSW
    p(1) = help.Owner
    p(3) = TextAt(text)
    p(4) = TextAt(caption)
    MemLong(VarPtr(p(5))) = Buttons
    If (Buttons And MB_HELP) <> 0 Then
        BoxEnter help
        p(7) = help.Id
        p(8) = AddressOf HelpPressed
    End If
    ' (MB_TASKMODAL looks after them all itself)
    If (Buttons And &H2000) = 0 Then held = HoldWindows(help.Owner)
    MsgBox = MessageBoxIndirectW(VarPtr(p(0)))
    If held <> 0 Then FreeWindows held
    If help.Id <> 0 Then BoxLeave VarPtr(help)
End Function

' Windows disables only the owner of a box; in VB6 all the program's forms wait for it (measure/m161-box-holds). This disables the thread's other
' windows that can be used; gives the list of them, which FreeWindows takes: the owner, how many, their handles.
Private Function HoldWindows(ByVal Owner As LongLong) As LongLong
    Dim p As LongLong, k As Long, rc As Long
    p = MemAlloc(8 * MOST_HELD + 16)
    MemLongLong(p) = Owner
    MemLongLong(p + 8) = 0
    rc = EnumThreadWindows(GetCurrentThreadId(), AddressOf HeldWindow, p)
    For k = 1 To MemLongLong(p + 8): rc = EnableWindow(MemLongLong(p + 8 + 8 * k), 0): Next
    HoldWindows = p
End Function

Private Function HeldWindow(ByVal hWnd As LongPtr, ByVal List As LongPtr) As Long
    HeldWindow = 1
    If hWnd = MemLongLong(List) Or MemLongLong(List + 8) = MOST_HELD Then Exit Function
    If IsWindowVisible(hWnd) = 0 Or IsWindowEnabled(hWnd) = 0 Then Exit Function
    MemLongLong(List + 8) = MemLongLong(List + 8) + 1
    MemLongLong(List + 8 + 8 * MemLongLong(List + 8)) = hWnd
End Function

Private Sub FreeWindows(ByVal List As LongLong)
    Dim k As Long, h As LongLong, rc As Long
    For k = 1 To MemLongLong(List + 8)
        h = MemLongLong(List + 8 + 8 * k)
        If IsWindow(h) <> 0 Then rc = EnableWindow(h, 1)
    Next
    MemFree List
End Sub

' The address of a text that is never 0 (Windows shows "Error" for a caption that is not there).
Private Function TextAt(Text As String) As LongLong
    TextAt = StrPtr(Text)
    If TextAt = 0 Then TextAt = StrPtr("")
End Function

Private Sub BoxEnter(ByRef Help As HelpWanted)
    SysLockEnter BoxLock
    BoxCount = BoxCount Mod 2147483647 + 1
    Help.Id = BoxCount
    Help.NextBox = Boxes
    Boxes = VarPtr(Help)
    SysLockLeave BoxLock
End Sub

Private Sub BoxLeave(ByVal Which As LongLong)
    Dim p As LongLong
    SysLockEnter BoxLock
    If Boxes = Which Then
        Boxes = MemLongLong(Which + 32)
    Else
        p = Boxes
        Do While MemLongLong(p + 32) <> Which
            p = MemLongLong(p + 32)
        Loop
        MemLongLong(p + 32) = MemLongLong(Which + 32)
    End If
    SysLockLeave BoxLock
End Sub

' The Help button or F1 in a MsgBox: Info is a HELPINFO, with the box's number as its context.
Private Sub HelpPressed(ByVal Info As LongPtr)
    Dim h As LongLong, s As String, id As LongLong
    id = MemLong(Info + 24)
    SysLockEnter BoxLock
    h = Boxes
    Do While h <> 0
        If MemLongLong(h + 24) = id Then Exit Do
        h = MemLongLong(h + 32)
    Loop
    SysLockLeave BoxLock
    If h = 0 Then Exit Sub                         ' (this thread is in that box: it stays until this returns)
    s = StrTake(StrCopy(MemLongLong(h)))
    ShowHelp MemLongLong(h + 16), s, MemLongLong(h + 8)
End Sub

' ---------------------------------------------------------------- InputBox

Private Const ID_OK As Long = 1
Private Const ID_CANCEL As Long = 2
Private Const ID_EDIT As Long = 4900                ' the numbers VB6's box has
Private Const ID_PROMPT As Long = 4901
Private Const ID_HELP As Long = 4902

Private Type InputState
    Prompt As String
    Title As String
    Text As String
    HelpFile As String
    Topic As LongLong
    Left As LongLong                               ' twips; NOWHERE when not given
    Top As LongLong
End Type

Public Function InputBox(Prompt As Variant, Optional Title As Variant, Optional Default As Variant, Optional XPos As Variant, _
    Optional YPos As Variant, Optional HelpFile As Variant, Optional Context As Variant) As String
    Dim st As InputState, t As String, r As LongLong, owner As LongLong, held As LongLong
    st.Prompt = Prompt
    If IsMissing(Title) Then st.Title = AppTitle() Else st.Title = Title
    If Not IsMissing(Default) Then st.Text = Default
    st.Left = NOWHERE
    st.Top = NOWHERE
    If Not IsMissing(XPos) Then st.Left = CLng(XPos)
    If Not IsMissing(YPos) Then st.Top = CLng(YPos)
    HelpArgs HelpFile, Context, st.HelpFile, st.Topic
    If ProjectUnattended <> 0 Then
        LogBox "InputBox: " & IIf(IsMissing(Title), " ", st.Title) & ", " & st.Prompt & ", returned " & st.Text
        InputBox = st.Text
        Exit Function
    End If
    t = InputTemplate()
    owner = GetActiveWindow()
    held = HoldWindows(owner)
    r = DialogBoxIndirectParamW(0, StrPtr(t), owner, AddressOf InputProc, VarPtr(st))
    FreeWindows held
    If r = -1 Then RaiseNumber 7
    If r = ID_OK Then InputBox = st.Text           ' (never vbNullString: that says Cancel)
End Function

' The box as Windows wants it described (DLGTEMPLATE, in units that follow the size of the letters): VB6's places and sizes.
Private Function InputTemplate() As String
    ' DS_MODALFRAME, DS_SETFONT, DS_NOIDLEMSG, WS_POPUP, WS_CAPTION, WS_SYSMENU; it is shown once it is in its place
    InputTemplate = DoubleWord(&H80C801C0) & DoubleWord(0) & ChrW$(5) & Places(0, 0, 238, 74) & ChrW$(0) & ChrW$(0) & ChrW$(0) & _
        ChrW$(8) & "MS Sans Serif" & ChrW$(0) & ChrW$(0)
    InputTemplate = InputTemplate & Item(&H50020080, 0, 6, 6, 178, 45, ID_PROMPT, 130, "")
    InputTemplate = InputTemplate & Item(&H50010080, &H200, 6, 56, 226, 12, ID_EDIT, 129, "")
    InputTemplate = InputTemplate & Item(&H50010001, 0, 192, 6, 40, 14, ID_OK, 128, "OK")
    InputTemplate = InputTemplate & Item(&H50010000, 0, 192, 23, 40, 14, ID_CANCEL, 128, "Cancel")
    InputTemplate = InputTemplate & Item(&H40010000, 0, 192, 40, 40, 14, ID_HELP, 128, "&Help")
End Function

' One control; each starts at a multiple of four bytes.
Private Function Item(ByVal Style As Long, ByVal ExStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, _
    ByVal Id As Long, ByVal Class As Long, ByVal Text As String) As String
    Item = DoubleWord(Style) & DoubleWord(ExStyle) & Places(X, Y, W, H) & ChrW$(Id) & ChrW$(65535) & ChrW$(Class) & Text & ChrW$(0) & ChrW$(0)
    If Len(Item) Mod 2 = 1 Then Item = Item & ChrW$(0)
End Function

Private Function DoubleWord(ByVal Value As Long) As String
    DoubleWord = ChrW$(Value And 65535) & ChrW$((Value And 4294967295^) \ 65536)
End Function

Private Function Places(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long) As String
    Places = ChrW$(X) & ChrW$(Y) & ChrW$(W) & ChrW$(H)
End Function

' What happens in the box. The address of its InputState is kept in the box (DWLP_USER, 16).
Private Function InputProc(ByVal hDlg As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim st As LongLong, r As LongLong
    If Msg = 272 Then                              ' WM_INITDIALOG
        r = SetWindowLongPtrW(hDlg, 16, L)
        InputStart hDlg, L
        Exit Function                              ' (0: the focus is where InputStart put it)
    End If
    st = GetWindowLongPtrW(hDlg, 16)
    If st = 0 Then Exit Function
    If Msg = 273 Then                              ' WM_COMMAND
        Select Case W And 65535
        Case ID_OK
            InputTake hDlg, st
            r = EndDialog(hDlg, ID_OK)
        Case ID_CANCEL
            r = EndDialog(hDlg, ID_CANCEL)
        Case ID_HELP
            InputHelp hDlg, st
        End Select
        InputProc = 1
    ElseIf Msg = 83 Then                           ' WM_HELP: F1
        InputHelp hDlg, st
        InputProc = 1
    End If
End Function

Private Sub InputStart(ByVal hDlg As LongLong, ByVal At As LongLong)
    Dim rc As LongLong, e As LongLong, box(0 To 3) As Long, area(0 To 3) As Long, x As LongLong, y As LongLong
    rc = SetWindowTextW(hDlg, MemLongLong(At + 8))
    rc = SetWindowTextW(GetDlgItem(hDlg, ID_PROMPT), MemLongLong(At))
    e = GetDlgItem(hDlg, ID_EDIT)
    rc = SendMessageW(e, &HC5, 0, 0)               ' EM_SETLIMITTEXT: as much as there can be
    rc = SetWindowTextW(e, MemLongLong(At + 16))
    rc = SendMessageW(e, &HB1, 0, -1)              ' EM_SETSEL: all of it
    If StrLenB(MemLongLong(At + 24)) > 0 Then rc = ShowWindow(GetDlgItem(hDlg, ID_HELP), 5)
    rc = GetWindowRect(hDlg, VarPtr(box(0)))
    rc = SystemParametersInfoW(48, 0, VarPtr(area(0)), 0)      ' SPI_GETWORKAREA
    ' in the middle, a third of the way down
    x = area(0) + (area(2) - area(0) - (box(2) - box(0))) \ 2
    y = area(1) + (area(3) - area(1) - (box(3) - box(1))) \ 3
    If MemLongLong(At + 40) <> NOWHERE Then x = Pixels(MemLongLong(At + 40), 88)
    If MemLongLong(At + 48) <> NOWHERE Then y = Pixels(MemLongLong(At + 48), 90)
    rc = SetWindowPos(hDlg, 0, x, y, 0, 0, 5)      ' SWP_NOSIZE, SWP_NOZORDER
    rc = ShowWindow(hDlg, 5)
    rc = SetFocus(e)
End Sub

' Twips in pixels; Which: 88 across, 90 down (LOGPIXELSX, LOGPIXELSY). Never beyond an Integer, where windows end.
Private Function Pixels(ByVal Twips As LongLong, ByVal Which As Long) As Long
    Dim dc As LongLong, n As Long, rc As Long
    dc = GetDC(0)
    n = GetDeviceCaps(dc, Which)
    rc = ReleaseDC(0, dc)
    Pixels = Twips * n \ 1440
    If Pixels > 32000 Then Pixels = 32000
    If Pixels < -32000 Then Pixels = -32000
End Function

' The text in the box becomes the InputState's.
Private Sub InputTake(ByVal hDlg As LongLong, ByVal At As LongLong)
    Dim e As LongLong, n As LongLong, s As LongLong, got As Long
    e = GetDlgItem(hDlg, ID_EDIT)
    n = GetWindowTextLengthW(e)
    s = StrAlloc(n * 2)
    If n > 0 Then got = GetWindowTextW(e, s, n + 1)
    StrFree MemLongLong(At + 16)
    MemLongLong(At + 16) = s
End Sub

Private Sub InputHelp(ByVal hDlg As LongLong, ByVal At As LongLong)
    Dim s As String
    s = StrTake(StrCopy(MemLongLong(At + 24)))
    ShowHelp hDlg, s, MemLongLong(At + 32)
End Sub

' ---------------------------------------------------------------- AppActivate

Private Const MOST_WINDOWS As LongLong = 65536     ' a desktop holds fewer

' Gives the focus to the window with this title (else the first that starts with it, else the first that ends with it), or to a
' window of the process with this number, as Shell gives it.
Public Sub AppActivate(Title As Variant, Optional Wait As Variant)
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

' ---------------------------------------------------------------- SendKeys

' Types the keys into the window that has the focus (DesktopData.KeysOf). Nothing is sent when there is a fault in the text.
Public Sub SendKeys(Text As String, Optional Wait As Variant)
Attribute SendKeys.UBE_ArgNames = "String Wait"
    Dim q As KeyList, doWait As Boolean
    If Not IsMissing(Wait) Then doWait = Wait
    q.Layout = SysKeyLayout()
    KeysOf Text, q
    SysSendKeys q
    If doWait Then SysDoEvents
End Sub
