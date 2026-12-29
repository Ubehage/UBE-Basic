Attribute VB_Name = "Boxes"
' The boxes of MsgBox, InputBox and an error that ends the program, on Linux. They look and act as Windows' message box and VB6's InputBox. A box
' belongs to the thread that shows it: each thread that has windows has its own connection to the X server and its own messages, as in Windows.
Option Explicit

Public BoxCopy As LongLong                          ' gets the text of a box when Ctrl+C is pressed: the address of a procedure as windows have
                                                    ' them, with the text's StrPtr as wParam; 0 while nothing of the clipboard is used

Private Const BOX_CLASS As String = "UBE.Box"
Private Const ID_OK As Long = 1
Private Const ID_CANCEL As Long = 2
Private Const ID_HELP As Long = 9
Private Const ID_EDIT As Long = 4900                 ' the number VB6's box has
Private Const DT_WRAP As Long = &H2850               ' DT_WORDBREAK, DT_EXPANDTABS, DT_NOPREFIX, DT_EDITCONTROL
Private Const MB_HELP As Long = &H4000

' The size of a letter: places in a box are in quarters of BaseX and eighths of BaseY, as in Windows.
Private PerThread BaseX As Long
Private PerThread BaseY As Long
Private PerThread mOpen As LongLong                 ' the box that is open: of several the last
Private mErrorShown As Boolean                      ' one box is enough: an error in it must not show the next

' OK, Cancel, Abort, Retry, Ignore, Yes, No, Help as Windows says them.
Private Const WORDS As String = "|en OK,Cancel,&Abort,&Retry,&Ignore,&Yes,&No,Help|da OK,Annuller,&Afbryd,&Forsøg igen,&Ignorer,&Ja,&Nej,Hjælp|" & _
    "de OK,Abbrechen,&Abbrechen,&Wiederholen,&Ignorieren,&Ja,&Nein,Hilfe|fr OK,Annuler,&Abandonner,&Réessayer,&Ignorer,&Oui,&Non,Aide|" & _
    "es Aceptar,Cancelar,&Anular,&Reintentar,&Omitir,&Sí,&No,Ayuda|it OK,Annulla,&Interrompi,&Riprova,I&gnora,&Sì,&No,?|" & _
    "nl OK,Annuleren,&Afbreken,&Opnieuw,&Negeren,&Ja,&Nee,Help|sv OK,Avbryt,&Avbryt,&Försök igen,&Ignorera,&Ja,&Nej,Hjälp|" & _
    "nb OK,Avbryt,&Avbryt,&Prøv på nytt,&Ignorer,&Ja,&Nei,Hjelp|fi OK,Peruuta,&Keskeytä,&Yritä uudelleen,&Ohita,&Kyllä,&Ei,Ohje|" & _
    "pt OK,Cancelar,&Abortar,&Repetir,&Ignorar,&Sim,&Não,Ajuda|is Í lagi,Hætta við,&Hætta,&Reyna aftur,H&unsa,&Já,&Nei,Hjálp|" & _
    "pl OK,Anuluj,&Przerwij,Ponów p&róbę,&Ignoruj,&Tak,&Nie,Pomoc|cs OK,Storno,&Přerušit,&Opakovat,&Ignorovat,&Ano,&Ne,Nápověda|" & _
    "sk OK,Zrušiť,P&rerušiť,&Znova,&Ignorovať,Án&o,&Nie,Pomocník|hu OK,Mégse,&Leállítás,&Ismét,&Kihagyás,&Igen,&Nem,Súgó|" & _
    "ro OK,Anulare,A&bandonare,&Reîncercare,&Ignorare,&Da,&Nu,Ajutor|tr Tamam,İptal,&Durdur,&Yeniden Dene,Yok&say,&Evet,&Hayır,Yardım|" & _
    "ru ОК,Отмена,П&рервать,&Повтор,П&ропустить,&Да,&Нет,Справка|uk ОК,Скасувати,&Перервати,П&овторити,&Ігнорувати,&Так,&Ні,Довідка|" & _
    "el OK,Άκυρο,&Ματαίωση,&Επανάληψη,&Παράβλεψη,&Ναι,Ό&χι,Βοήθεια|ja OK,キャンセル,中止(&A),再試行(&R),無視(&I),はい(&Y),いいえ(&N),ヘルプ|" & _
    "zh_CN 确定,取消,中止(&A),重试(&R),忽略(&I),是(&Y),否(&N),帮助|zh_TW 確定,取消,中止(&A),重試(&R),略過(&I),是(&Y),否(&N),說明|" & _
    "ko 확인,취소,중단(&A),다시 시도(&R),무시(&I),예(&Y),아니요(&N),도움말|"

' ---------------------------------------------------------------- MsgBox

' Shows a box and gives the button that was pressed. Style: MsgBox's.
Public Function ShowMessage(ByVal Text As String, ByVal Title As String, ByVal Style As Long, ByVal HelpFile As String, ByVal Topic As LongLong) As Long
    Dim d As BoxData, h As LongLong, s As Long, ids() As String, dc As LongLong, old As LongLong, area(0 To 3) As Long, words(0 To 3) As String
    Dim n As Long, i As Long, wide As Long, high As Long, bw As Long, gap As Long, r(0 To 3) As Long, x As Long, k As Long, icons As Long
    Dim ex As Long, first As Long, mostW As Long, mostH As Long, sides As Long, tw As Long, th As Long
    Set d = New BoxData
    d.Text = Text: d.Title = Title: d.HelpFile = HelpFile: d.Topic = Topic
    d.Icon = Style And 240
    d.Copies = True
    ids = Split(Choose((Style And 15) + 1, "1", "1 2", "3 4 5", "6 7 2", "6 7", "4 2") & IIf((Style And MB_HELP) <> 0, " 9", ""), " ")
    n = UBound(ids) + 1
    If (Style And 15) = vbOKOnly Then d.EscId = ID_OK
    If InStr(1, Join(ids, " "), "2") > 0 Then d.EscId = ID_CANCEL
    first = (Style \ 256) And 3
    If first >= n Then first = 0
    StartBox d, "Segoe UI", 9
    Win32.SystemParametersInfoW 48, 0, VarPtr(area(0)), 0                 ' SPI_GETWORKAREA

    ' the text: its longest line, else 278 units, 5/8, 3/4 or 7/8 of the screen, the first with which all of it fits
    s = &H80C00000 Or IIf(d.EscId <> 0, &H80000, 0)                       ' WS_POPUP, WS_CAPTION, WS_SYSMENU
    ex = 1                                                                ' WS_EX_DLGMODALFRAME
    If (Style And (vbSystemModal Or &H40000)) <> 0 Then s = s And &H7FFFFFFF: ex = 9      ' WS_EX_TOPMOST
    Win32.AdjustWindowRectEx VarPtr(r(0)), s, 0, ex
    mostW = area(2) - area(0) - (r(2) - r(0)): mostH = area(3) - area(1) - (r(3) - r(1))
    If d.Icon <> 0 Then d.IconSize = Win32.GetSystemMetrics(11): icons = d.IconSize + Across(6)
    d.IconX = Across(14): d.IconY = Down(14)
    d.TextX = d.IconX + icons
    sides = d.TextX + Across(20)
    d.Flags = DT_WRAP Or IIf((Style And vbMsgBoxRight) <> 0, 2, 0) Or IIf((Style And vbMsgBoxRtlReading) <> 0, &H20000, 0)      ' DT_RIGHT, DT_RTLREADING
    dc = Win32.GetDC(0)
    old = Win32.SelectObject(dc, d.Font)
    Measure dc, Text, d.Flags And Not 16, 32000, tw, th
    wide = tw
    For i = 0 To 4
        If i > 0 Then k = Choose(i, Across(278), (area(2) - area(0)) * 5 \ 8, (area(2) - area(0)) * 3 \ 4, (area(2) - area(0)) * 7 \ 8)
        If i = 0 Then k = wide
        If k > mostW - sides Then k = mostW - sides
        If i > 0 Or wide <= Across(278) Then
            Measure dc, Text, d.Flags, k, tw, th
            If th + Foots() <= mostH Then Exit For
        End If
    Next
    If tw > mostW - sides Then tw = mostW - sides
    If th > mostH - Foots() Then th = mostH - Foots()

    ' the buttons: all as wide as the widest
    bw = Across(50)
    For i = 0 To n - 1
        words(i) = Word(Choose(Val(ids(i)), 0, 1, 2, 3, 4, 5, 6, 0, 7))
        Measure dc, words(i), 32, 32000, k, high                          ' DT_SINGLELINE
        If k + Across(8) > bw Then bw = k + Across(8)
    Next
    gap = BaseX * 17 \ 12
    wide = sides + tw
    If wide < n * bw + (n - 1) * gap + 2 * Across(10) Then wide = n * bw + (n - 1) * gap + 2 * Across(10)
    Measure dc, Title, 2080, 32000, k, high                               ' DT_NOPREFIX: the caption with its button
    k = k + k \ 8 + Across(30)
    If k > wide Then wide = IIf(k > mostW, mostW, k)
    Win32.SelectObject dc, old
    Win32.ReleaseDC 0, dc
    high = IIf(th > d.IconSize, th, d.IconSize)
    d.TextY = d.IconY + (high - th + IIf(th < d.IconSize, 3, 0)) \ 2
    d.TextW = wide - sides: d.TextH = th
    d.Foot = high + 28 * BaseY \ 8
    high = high + Foots()

    h = MakeBox(d, s, ex, wide, high, area, 2)
    For i = 0 To n - 1
        k = n - 1 - i
        x = Int(wide - Across(10) - bw - k * (bw + BaseX * 17 / 12))
        AddButton d, h, Val(ids(i)), words(i), x, d.Foot + Int(7 * BaseY / 8), bw, Down(14)
    Next
    d.Default = d.Kid(first)
    d.Focus = d.Default
    Win32.MessageBeep Style And 240
    ShowMessage = RunBox(d, h)
End Function

' The height of all but the text.
Private Function Foots() As Long
    Foots = Down(54)
End Function

Private Sub Measure(ByVal Dc As LongLong, ByVal Text As String, ByVal Flags As Long, ByVal Most As Long, ByRef Wide As Long, ByRef High As Long)
    Dim r(0 To 3) As Long
    Wide = 0: High = 0
    If Text = "" Then Exit Sub
    r(2) = Most
    Win32.DrawTextW Dc, StrPtr(Text), Len(Text), VarPtr(r(0)), (Flags And &HFFFFFFFD) Or 1024      ' DT_CALCRECT
    Wide = r(2): High = r(3)
End Sub

' ---------------------------------------------------------------- InputBox

' Shows VB6's box; False for Cancel. Entry is the text before and after; X and Y are pixels, or NOWHERE.
Public Function ShowInput(ByVal Prompt As String, ByVal Title As String, ByRef Entry As String, ByVal HelpFile As String, ByVal Topic As LongLong, _
    ByVal X As LongLong, ByVal Y As LongLong) As Boolean
    Dim d As BoxData, h As LongLong, area(0 To 3) As Long, text As String, class As String, i As Long
    Set d = New BoxData
    d.Text = Prompt: d.Title = Title: d.HelpFile = HelpFile: d.Topic = Topic
    d.EscId = ID_CANCEL
    d.Flags = DT_WRAP
    StartBox d, "MS Sans Serif", 8
    d.TextX = Across(6): d.TextY = Down(6): d.TextW = Across(178): d.TextH = Down(45)
    Win32.SystemParametersInfoW 48, 0, VarPtr(area(0)), 0
    h = MakeBox(d, &H80C80000, 1, Across(238), Down(74), area, 3, X, Y)
    class = Win32.EditClass()
    d.Edit = Win32.CreateWindowExW(&H200, StrPtr(class), 0, &H50010080, Across(6), Down(56), Across(226), Down(12), h, ID_EDIT, 0, 0)
    Win32.SendMessageW d.Edit, 48, d.Font, 0                              ' WM_SETFONT
    Win32.SendMessageW d.Edit, &HC5, 0, 0                                 ' EM_SETLIMITTEXT: as much as there can be
    Win32.SetWindowTextW d.Edit, StrPtr(Entry)
    Win32.SendMessageW d.Edit, &HB1, 0, -1                                ' EM_SETSEL: all of it
    d.AddKid d.Edit
    ' (VB6's box says these in English everywhere)
    For i = 0 To IIf(HelpFile = "", 1, 2)
        AddButton d, h, Choose(i + 1, ID_OK, ID_CANCEL, ID_HELP), Choose(i + 1, "OK", "Cancel", "&Help"), Across(192), Down(Choose(i + 1, 6, 23, 40)), _
            Across(40), Down(14)
    Next
    d.Default = d.Kid(1)
    d.Focus = d.Edit
    If RunBox(d, h) <> ID_OK Then Exit Function
    Entry = d.Entry
    ShowInput = True
End Function

' ---------------------------------------------------------------- what they share

' The font of a box and the unit of its places.
Private Sub StartBox(ByVal D As BoxData, ByVal Face As String, ByVal Points As Long)
    Dim dc As LongLong, dots As Long
    dc = Win32.GetDC(0)                                                   ' (the first use of the X server)
    dots = Win32.GetDeviceCaps(dc, 90)
    Win32.ReleaseDC 0, dc
    D.Font = Win32.CreateFontW(-(Points * dots + 36) \ 72, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, StrPtr(Face))
    BaseX = (6 * dots + 48) \ 96                                          ' (the letters of Tahoma 8 and of MS Sans Serif 8)
    BaseY = (13 * dots + 48) \ 96
End Sub

Private Function Across(ByVal Units As Long) As Long
    Across = (Units * BaseX + 2) \ 4
End Function

Private Function Down(ByVal Units As Long) As Long
    Down = (Units * BaseY + 4) \ 8
End Function

' The window of a box, not shown yet: Wide, High are its inside. It comes to the middle, 1/Part of the way down, or to X, Y.
Private Function MakeBox(ByVal D As BoxData, ByVal Style As Long, ByVal ExStyle As Long, ByVal Wide As Long, ByVal High As Long, Area() As Long, _
    ByVal Part As Long, Optional ByVal X As LongLong = NOWHERE, Optional ByVal Y As LongLong = NOWHERE) As LongLong
    Dim wc(0 To 9) As LongLong, r(0 To 3) As Long, class As String
    class = BOX_CLASS
    MemLong(VarPtr(wc(0))) = 80
    wc(1) = AddressOf BoxProc
    wc(5) = Win32.LoadCursorW(0, 32512)
    wc(8) = StrPtr(class)
    Win32.RegisterClassExW VarPtr(wc(0))
    r(2) = Wide: r(3) = High
    Win32.AdjustWindowRectEx VarPtr(r(0)), Style, 0, ExStyle
    Wide = r(2) - r(0): High = r(3) - r(1)
    If X = NOWHERE Then X = Area(0) + (Area(2) - Area(0) - Wide) \ 2
    If Y = NOWHERE Then Y = Area(1) + (Area(3) - Area(1) - High) \ Part
    MakeBox = Win32.CreateWindowExW(ExStyle, StrPtr(class), StrPtr(D.Title), Style, X, Y, Wide, High, Win32.GetActiveWindow(), 0, 0, 0)
    If MakeBox = 0 Then RaiseNumber 7
    Win32.SetWindowLongPtrW MakeBox, 0, ObjPtr(D)                         ' (RunBox's caller holds it as long as the window lives)
End Function

Private Sub AddButton(ByVal D As BoxData, ByVal Box As LongLong, ByVal Id As Long, ByVal Text As String, ByVal X As Long, ByVal Y As Long, _
    ByVal Wide As Long, ByVal High As Long)
    Dim h As LongLong, class As String
    class = Win32.ButtonClass()
    h = Win32.CreateWindowExW(0, StrPtr(class), StrPtr(Text), &H50010000, X, Y, Wide, High, Box, Id, 0, 0)
    Win32.SendMessageW h, 48, D.Font, 0
    D.AddKid h
End Sub

Private Function BoxOf(ByVal hWnd As LongLong) As BoxData
    Dim d As BoxData
    MemLongLong(VarPtr(d)) = Win32.GetWindowLongPtrW(hWnd, 0)             ' borrowed
    Set BoxOf = d
    MemLongLong(VarPtr(d)) = 0
End Function

' A key's message at M, that something else than RunBox took: 1: it was one of the open box's.
Private Function BoxKey(ByVal M As LongLong, ByVal Unused As LongLong) As Long
    Dim d As BoxData
    Set d = BoxOf(mOpen)
    If d Is Nothing Then Exit Function
    If KeyTaken(d, mOpen, MemLongLong(M), MemLong(M + 8), MemLongLong(M + 16)) Then BoxKey = 1: Settle d
End Function

' Shows the box and handles all messages of the thread until a button is pressed. Every window of the thread is disabled meanwhile, as in
' VB6 (measure/m161-box-holds).
Private Function RunBox(ByVal D As BoxData, ByVal Box As LongLong) As Long
    Dim msg(0 To 5) As LongLong, w As WinData, off() As LongLong, n As Long, i As Long, owner As LongLong, outer As LongLong
    ReDim off(0 To 7)
    outer = mOpen
    mOpen = Box: BoxKeys = AddressOf BoxKey
    owner = Win32.GetWindow(Box, 4)                                       ' GW_OWNER
    Set w = Root.FirstKid
    Do Until w Is Nothing
        If w.Handle <> Box And (w.Handle = owner Or w.IsShown) And Win32.IsWindowEnabled(w.Handle) <> 0 Then
            If n > UBound(off) Then ReDim Preserve off(0 To n * 2)
            off(n) = w.Handle
            n = n + 1
        End If
        Set w = w.NextKid
    Loop
    For i = 0 To n - 1: Win32.EnableWindow off(i), 0: Next
    ObjDefault OthersAtModal, 1, 0
    ShowDefault D
    Win32.ShowWindow Box, 5
    Do While D.Answer = 0
        If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) = 0 Then
            If D.Answer = 0 Then Win32.WaitMessage
        ElseIf MemLong(VarPtr(msg(1))) = 18 Then                          ' WM_QUIT is for the loop outside
            Win32.PostQuitMessage msg(2)
            Exit Do
        Else
            If Not KeyTaken(D, Box, msg(0), MemLong(VarPtr(msg(1))), msg(2)) Then
                Win32.TranslateMessage VarPtr(msg(0))
                Win32.DispatchMessageW VarPtr(msg(0))
            End If
            If D.Answer = 0 Then Settle D
        End If
    Loop
    If D.Edit <> 0 And D.Answer = ID_OK Then D.Entry = TextIn(D.Edit)
    mOpen = outer
    If outer = 0 Then BoxKeys = 0
    ' the owner first, so that it is the one that becomes active
    If owner <> 0 Then
        For i = 0 To n - 1: If off(i) = owner Then Win32.EnableWindow owner, 1
        Next
    End If
    ObjDefault OthersAtModal, 2, 0
    For i = n - 1 To 0 Step -1: Win32.EnableWindow off(i), 1: Next
    Win32.DestroyWindow Box
    Win32.DeleteObject D.Font
    If D.Answer > 0 Then RunBox = D.Answer
End Function

' (never without memory, also for no text: InputBox's vbNullString says Cancel)
Private Function TextIn(ByVal hWnd As LongLong) As String
    Dim n As Long, s As LongLong
    n = Win32.GetWindowTextLengthW(hWnd)
    s = StrAlloc(n * 2&)
    If n > 0 Then Win32.GetWindowTextW hWnd, s, n + 1
    TextIn = StrTake(s)
End Function

' The focus may be on another control now: a button that has it is the one Enter presses, elsewhere the first one is.
Private Sub Settle(ByVal D As BoxData)
    Dim h As LongLong, i As Long
    h = Win32.GetFocus()
    If h = D.Focus Then Exit Sub
    For i = 0 To D.Count - 1
        If D.Kid(i) = h Then
            D.Focus = h
            D.Default = IIf(h = D.Edit, D.Kid(1), h)
            ShowDefault D
        End If
    Next
End Sub

Private Sub ShowDefault(ByVal D As BoxData)
    Dim i As Long, style As Long
    For i = 0 To D.Count - 1
        If D.Kid(i) <> D.Edit Then
            style = -(D.Kid(i) = D.Default)                               ' BS_DEFPUSHBUTTON
            If (Win32.GetWindowLongPtrW(D.Kid(i), -16) And 15) <> style Then Win32.SendMessageW D.Kid(i), 244, style, 1      ' BM_SETSTYLE
        End If
    Next
End Sub

' The keys that belong to the box and not to the control with the focus.
Private Function KeyTaken(ByVal D As BoxData, ByVal Box As LongLong, ByVal hWnd As LongLong, ByVal Msg As Long, ByVal Key As LongLong) As Boolean
    Dim turn As Long, i As Long, s As String
    If Msg < 256 Or Msg > 262 Then Exit Function
    If hWnd <> Box And Win32.IsChild(Box, hWnd) = 0 Then Exit Function
    Select Case Msg
    Case 256                                                              ' WM_KEYDOWN
        KeyTaken = True
        Select Case Key
        Case 9: turn = IIf(Win32.GetKeyState(16) < 0, -1, 1)
        Case 37, 38: turn = -1
        Case 39, 40: turn = 1
        Case 13: Win32.SendMessageW Box, 273, Win32.GetWindowLongPtrW(D.Default, -12), D.Default      ' WM_COMMAND
        Case 27: Press D, D.EscId
        Case 112: Help D
        Case 67, 45                                                       ' C, Ins
            KeyTaken = D.Copies And Win32.GetKeyState(17) < 0
            If KeyTaken Then CopyText D
        Case Else: KeyTaken = False
        End Select
        If turn <> 0 Then
            If Key <> 9 And D.Focus = D.Edit Then KeyTaken = False: Exit Function
            Win32.SetFocus D.After(D.Focus, turn)
        End If
    Case 258, 262                                                         ' WM_CHAR, WM_SYSCHAR: an underlined letter
        If Msg = 258 And D.Focus = D.Edit Or Key <= 32 Then Exit Function
        s = UCase$(ChrW$(Key))
        For i = 0 To D.Count - 1
            If D.Kid(i) <> D.Edit Then
                If UCase$(Mid$(Marked(TextIn(D.Kid(i))), 1, 1)) = s Then
                    Win32.SetFocus D.Kid(i)
                    Win32.SendMessageW D.Kid(i), 245, 0, 0                ' BM_CLICK
                    KeyTaken = True
                    Exit Function
                End If
            End If
        Next
    End Select
End Function

' What follows the & of a caption.
Private Function Marked(ByVal Text As String) As String
    Dim i As Long
    i = InStr(1, Text, "&")
    If i > 0 Then Marked = Mid$(Text, i + 1)
End Function

Private Sub Press(ByVal D As BoxData, ByVal Id As Long)
    If Id = ID_HELP Then Help D Else D.Answer = Id
End Sub

' The desktop's own viewer opens the help file. (It has no way to go to a topic.)
Private Sub Help(ByVal D As BoxData)
    Dim id As LongLong
    If D.HelpFile <> "" Then SysShell "xdg-open """ & D.HelpFile & """", 1, id
End Sub

' As Windows' message box gives it to the clipboard.
Private Sub CopyText(ByVal D As BoxData)
    Dim s As String, line As String, i As Long
    If BoxCopy = 0 Then Exit Sub
    line = String$(27, "-") & vbCrLf
    s = line & D.Title & vbCrLf & line & D.Text & vbCrLf & line
    For i = 0 To D.Count - 1
        s = s & Replace(TextIn(D.Kid(i)), "&", "") & "   "
    Next
    s = s & vbCrLf & line
    Win32.CallWindowProcW BoxCopy, 0, 0, StrPtr(s), 0
End Sub

Private Function BoxProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim d As BoxData
    Set d = BoxOf(hWnd)
    If Not d Is Nothing Then
        Select Case Msg
        Case 15: Paint d, hWnd: Exit Function                             ' WM_PAINT
        Case 20: BoxProc = 1: Exit Function                               ' WM_ERASEBKGND
        Case 6                                                            ' WM_ACTIVATE
            If (W And 65535) <> 0 Then Win32.SetFocus d.Focus: Exit Function
        Case 7: Win32.SetFocus d.Focus: Exit Function                     ' WM_SETFOCUS
        Case 273                                                          ' WM_COMMAND: a button was clicked
            If W \ 65536 = 0 And (W And 65535) <> ID_EDIT Then Press d, W And 65535
            Exit Function
        Case 16: Press d, d.EscId: Exit Function                          ' WM_CLOSE
        Case 22                                                           ' WM_ENDSESSION: a signal ends the program
            If W <> 0 Then If FormMessage = 0 Then SysExit 143 Else d.Answer = -1
        Case 2: If d.Answer = 0 Then d.Answer = -1                        ' WM_DESTROY (its owner goes)
        End Select
    End If
    BoxProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

Private Sub Paint(ByVal D As BoxData, ByVal hWnd As LongLong)
    Dim ps(0 To 8) As LongLong, dc As LongLong, r(0 To 3) As Long, old As LongLong, foot As Long
    dc = Win32.BeginPaint(hWnd, VarPtr(ps(0)))
    Win32.GetClientRect hWnd, VarPtr(r(0))
    foot = r(3)
    If D.Foot > 0 Then
        r(3) = D.Foot
        Win32.FillRect dc, VarPtr(r(0)), Win32.GetSysColorBrush(5)        ' COLOR_WINDOW
        r(1) = r(3): r(3) = foot
    End If
    Win32.FillRect dc, VarPtr(r(0)), Win32.GetSysColorBrush(15)           ' COLOR_3DFACE
    If D.Icon <> 0 Then DrawSign dc, D.Icon, D.IconX, D.IconY, D.IconSize
    If D.Text <> "" Then
        old = Win32.SelectObject(dc, D.Font)
        Win32.SetBkMode dc, 1
        Win32.SetTextColor dc, Win32.GetSysColor(8)                       ' COLOR_WINDOWTEXT
        r(0) = D.TextX: r(1) = D.TextY: r(2) = D.TextX + D.TextW: r(3) = D.TextY + D.TextH
        Win32.DrawTextW dc, StrPtr(D.Text), Len(D.Text), VarPtr(r(0)), D.Flags
        Win32.SelectObject dc, old
    End If
    Win32.EndPaint hWnd, VarPtr(ps(0))
End Sub

' ---------------------------------------------------------------- the signs

' The sign of vbCritical, vbQuestion, vbExclamation or vbInformation, on white. Each dot is the mean of 16 places in it.
Private Sub DrawSign(ByVal Dc As LongLong, ByVal Icon As Long, ByVal X As Long, ByVal Y As Long, ByVal Size As Long)
    Dim h(0 To 9) As Long, bits As LongLong, bmp As LongLong, mem As LongLong, old As LongLong, i As Long, j As Long, k As Long, n(0 To 2) As Long
    Dim colors(0 To 2) As Long, c As Long
    colors(0) = &HFFFFFF: colors(2) = &HFFFFFF                            ' (red, green, blue)
    Select Case Icon
    Case vbCritical: colors(1) = &HC42B1C
    Case vbExclamation: colors(1) = &HFFB900: colors(2) = &H202020
    Case Else: colors(1) = &H1267C2
    End Select
    h(0) = 40: h(1) = Size: h(2) = -Size: h(3) = &H200001                 ' BITMAPINFOHEADER: 32 bits
    mem = Win32.CreateCompatibleDC(Dc)
    bmp = Win32.CreateDIBSection(mem, VarPtr(h(0)), 0, VarPtr(bits), 0, 0)
    old = Win32.SelectObject(mem, bmp)
    For j = 0 To Size - 1
        For i = 0 To Size - 1
            n(0) = 0: n(1) = 0: n(2) = 0
            For k = 0 To 15
                c = SignPart(Icon, (i + ((k And 3) + 0.5) / 4) * 32 / Size - 16, (j + (k \ 4 + 0.5) / 4) * 32 / Size - 16)
                n(c) = n(c) + 1
            Next
            c = 0
            For k = 0 To 2
                c = c Or ((n(0) * ((colors(0) \ 256 ^ k) And 255) + n(1) * ((colors(1) \ 256 ^ k) And 255) + n(2) * ((colors(2) \ 256 ^ k) And 255)) \ 16) * 256 ^ k
            Next
            MemLong(bits + (CLngLng(j) * Size + i) * 4) = c
        Next
    Next
    Win32.BitBlt Dc, X, Y, Size, Size, mem, 0, 0, &HCC0020
    Win32.SelectObject mem, old
    Win32.DeleteDC mem
    Win32.DeleteObject bmp
End Sub

' What is at a place of a sign of 32 by 32, 0, 0 being its middle: 0 nothing, 1 its body, 2 the mark on it.
Private Function SignPart(ByVal Icon As Long, ByVal X As Double, ByVal Y As Double) As Long
    Dim r As Double
    If Icon = vbExclamation Then
        ' a triangle with round corners: all that is within 2 of a smaller one
        X = Abs(X)
        If Not InTriangle(X, Y) Then Exit Function
        SignPart = 1
        If X <= 1.7 - (Y + 6) * 0.04 And Y >= -6 And Y <= 4.5 Then SignPart = 2
        If X * X + (Y - 8) * (Y - 8) <= 3.8 Then SignPart = 2
        Exit Function
    End If
    If X * X + Y * Y > 225 Then Exit Function
    SignPart = 1
    Select Case Icon
    Case vbCritical
        If Abs(X) + Abs(Y) <= 13 And (Abs(X - Y) <= 2.4 Or Abs(X + Y) <= 2.4) Then SignPart = 2
    Case vbInformation
        If Abs(X) <= 1.6 And Y >= -2.5 And Y <= 8 Then SignPart = 2
        If X * X + (Y + 6.5) * (Y + 6.5) <= 4 Then SignPart = 2
    Case Else
        r = Sqr(X * X + (Y + 3.8) * (Y + 3.8))
        If Abs(r - 4.4) <= 1.5 And Not (X < 0 And Y > -3.8) Then SignPart = 2
        If Abs(X) <= 1.5 And Y >= -0.9 And Y <= 4 Then SignPart = 2
        If X * X + (Y - 7.6) * (Y - 7.6) <= 3.6 Then SignPart = 2
    End Select
End Function

' The corners are at 0, -11.5 and 12.5, 10.5; X is not negative.
Private Function InTriangle(ByVal X As Double, ByVal Y As Double) As Boolean
    Dim t As Double, dx As Double, dy As Double
    If Y > 12.5 Or Y < -13.5 Then Exit Function
    If Y <= 10.5 And Y >= -11.5 Then If X <= (Y + 11.5) * 12.5 / 22 Then InTriangle = True: Exit Function
    If Y >= 10.5 And X <= 12.5 Then InTriangle = True: Exit Function
    t = (X * 12.5 + (Y + 11.5) * 22) / (12.5 * 12.5 + 22 * 22)            ' the nearest place on the side
    If t < 0 Then t = 0
    If t > 1 Then t = 1
    dx = X - t * 12.5: dy = Y + 11.5 - t * 22
    InTriangle = (dx * dx + dy * dy <= 4)
End Function

' ---------------------------------------------------------------- the words of the buttons

' Word Which of the list, from 0, in the user's language.
Private Function Word(ByVal Which As Long) As String
    Dim t As String, i As Long
    t = SysTongue()
    Select Case Left$(t, 2)
    Case "zh": t = IIf(t Like "zh_TW*" Or t Like "zh_HK*" Or t Like "zh_MO*", "zh_TW", "zh_CN")
    Case "no", "nn": t = "nb"
    Case Else: t = Left$(t, 2)
    End Select
    If t <> "" Then i = InStr(1, WORDS, "|" & t & " ")
    If i = 0 Then t = "en": i = 1
    i = i + Len(t) + 2
    Word = Split(Mid$(WORDS, i, InStr(i, WORDS, "|") - i), ",")(Which)
End Function

' ---------------------------------------------------------------- an error that ends the program

' SysShowError's box, by its address (SysLin.ErrorBox), so that only programs with windows carry it. Text: a StrPtr.
Public Function ShowErrorBox(ByVal Block As LongLong, ByVal Text As LongLong) As Long
    If mErrorShown Then Exit Function
    mErrorShown = True
    On Error Resume Next
    ShowMessage StrTake(StrCopy(Text)), AppTitle(), vbExclamation, "", 0
End Function
