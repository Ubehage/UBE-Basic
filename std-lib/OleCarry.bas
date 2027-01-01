Attribute VB_Name = "OleCarry"
' OLE drag and drop (vb6-lang/20-forms.md "OLE drag and drop"), the part that is the same on every system: what an automatic source holds,
' the events of the source and of what is under the mouse, what a control does by itself, and the mark where it would go. How the drag
' itself is done, and how data goes from one program to another, is in each system's OleDrag.bas.
Option Explicit

' what this program drags
Private PerFormThread mFrom As Visual                   ' Nothing: nothing
Private PerFormThread mData As DataObject
Private PerFormThread mHeldKey As Long                  ' the mouse button that holds it (MK_...), 0 while none has gone down
Private PerFormThread mEdit As LongLong                 ' the selected text of a window that the user drags, or 0
Private PerFormThread mFirst As Long
Private PerFormThread mLast As Long
Private PerFormThread mMovedItself As Boolean           ' it went to another place in the same text

' what is dragged over this program
Private PerFormThread mOver As Visual                   ' the form or control under the mouse, or Nothing
Private PerFormThread mSeen As DataObject
Private PerFormThread mX As Single
Private PerFormThread mY As Single
Private PerFormThread mKeys As Long
Private PerFormThread mMark As LongLong                 ' the window that shows where it would go, and the place there
Private PerFormThread mMarkAt(0 To 3) As Long
Private PerFormThread mMarkFrame As Boolean

' The left button goes down in the window hWnd (W and L: the message's). Not 0: the press began to drag something.
Public Function DragPressed(ByVal hWnd As LongLong, ByVal W As LongLong, ByVal L As LongLong) As Long
    Dim v As Visual, c As Control, held As Variant, effects As Long, up As Boolean
    Set v = VisualOf(hWnd)
    If v Is Nothing Then Exit Function
    If hWnd = v.Ground Then Set c = v.BoxUnder(PlaceIn(L, 0), PlaceIn(L, 16))
    If c Is Nothing Then If TypeOf v Is Control Then Set c = v
    If c Is Nothing Then Exit Function
    If c.OLEDragMode = 0 Then Exit Function
    mEdit = 0
    TakeHeld c, hWnd, L, held, effects
    If IsEmpty(held) Then Exit Function
    ' a click is not a drag: the mouse has to move
    If Not Moves(hWnd, up) Then
        If up Then Win32.PostMessageW hWnd, 514, W And Not 1^, L
        mEdit = 0
        If c.FormOf() Is Nothing Then DragPressed = 1
        Exit Function
    End If
    DragCarry c, held, effects
    mEdit = 0
    DragPressed = 1
End Function

' Waits, with the left button down in the window hWnd: True when the mouse moves as far as Windows wants for a drag; Up: the button went up
' before that. All else goes on meanwhile.
Private Function Moves(ByVal hWnd As LongLong, ByRef Up As Boolean) As Boolean
    Dim msg(0 To 5) As LongLong, p(0 To 1) As Long, q(0 To 1) As Long, what As Long
    Win32.GetCursorPos VarPtr(p(0))
    Win32.SetCapture hWnd
    Do While Win32.GetCapture() = hWnd
        If Win32.PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) = 0 Then
            Win32.WaitMessage
        Else
            what = MemLong(VarPtr(msg(1)))
            If what = 512 Then
                Win32.GetCursorPos VarPtr(q(0))
                If Abs(q(0) - p(0)) >= Win32.GetSystemMetrics(68) Or Abs(q(1) - p(1)) >= Win32.GetSystemMetrics(69) Then Moves = True: Exit Function
            ElseIf what = 514 Then
                Up = True
                Exit Do
            Else
                If what = 18 Then Win32.PostMessageW 0, 18, msg(2), 0: Exit Do             ' WM_QUIT
                MessageTaken 0, VarPtr(msg(0))
                If what = 256 And msg(2) = 27 Then Exit Do                                 ' Esc
            End If
        End If
    Loop
    If Win32.GetCapture() = hWnd Then Win32.ReleaseCapture
End Function

' ---------------------------------------------------------------- what an automatic source holds

' The mouse went down in the window hWnd of C on something that can be dragged: a text, files (an array) or a picture; Empty: it did not.
Private Sub TakeHeld(ByVal C As Control, ByVal hWnd As LongLong, ByVal L As LongLong, ByRef Held As Variant, ByRef Effects As Long)
    Dim p As StdPicture
    Effects = 3
    Select Case C.OleKind
    Case 1, 3
        If C.OleKind = 3 Then If hWnd <> C.OlePart Then Exit Sub
        If Win32.SendMessageW(hWnd, 210, 0, 0) <> 0 Then Exit Sub                                ' EM_GETPASSWORDCHAR: nobody may see that text
        Win32.SendMessageW hWnd, 176, VarPtr(mFirst), VarPtr(mLast)                              ' EM_GETSEL
        If mFirst = mLast Then Exit Sub
        If Win32.GetFocus() <> hWnd And (Win32.GetWindowLongPtrW(hWnd, -16) And 256) = 0 Then Exit Sub      ' ES_NOHIDESEL: else it is not seen
        If Not OnSelection(hWnd, PlaceIn(L, 0), PlaceIn(L, 16)) Then Exit Sub
        If (Win32.GetWindowLongPtrW(hWnd, -16) And 2048) <> 0 Then Effects = 1                   ' ES_READONLY
        Held = EditText(hWnd, mFirst, mLast)
        mEdit = hWnd
    Case 2, 5, 6
        Effects = 1
        C.OleItems L, Held
    Case 4
        Set p = C.OlePicture
        If p.IsEmpty Then Exit Sub
        If p.Type = vbPicTypeIcon Then Exit Sub
        Set Held = p
    End Select
End Sub

Private Function EditText(ByVal hWnd As LongLong, ByVal First As Long, ByVal Last As Long) As String
    Dim n As LongLong, s As LongLong
    n = Win32.GetWindowTextLengthW(hWnd)
    If n = 0 Then Exit Function
    s = StrAlloc(n * 2)
    n = Win32.GetWindowTextW(hWnd, s, n + 1)
    EditText = Mid$(StrTake(s), First + 1, Last - First)
End Function

' How high a line is, and how wide the text at P.
Private Sub Measure(ByVal hWnd As LongLong, ByVal P As LongLong, ByRef Wide As Long, ByRef High As Long)
    Dim dc As LongLong, old As LongLong, size As LongLong
    dc = Win32.GetDC(hWnd)
    old = Win32.SelectObject(dc, Win32.SendMessageW(hWnd, 49, 0, 0))                              ' WM_GETFONT
    Win32.GetTextExtentPoint32W dc, P, 1, VarPtr(size)
    Win32.SelectObject dc, old
    Win32.ReleaseDC hWnd, dc
    Wide = size And &H7FFFFFFF^: High = size \ 4294967296^
End Sub

' Where the character with the number At begins (after the last one: where that ends), in pixels; High: how high its line is.
Private Sub PlaceOf(ByVal hWnd As LongLong, ByVal At As Long, ByRef X As Long, ByRef Y As Long, ByRef High As Long)
    Dim r As LongLong, w As Long, c As String, area(0 To 3) As Long
    c = "X"
    If At > 0 And At >= Win32.GetWindowTextLengthW(hWnd) Then
        c = EditText(hWnd, At - 1, At)
        r = Win32.SendMessageW(hWnd, 214, At - 1, 0)                                             ' EM_POSFROMCHAR
        Measure hWnd, StrPtr(c), w, High
        If c = vbLf Then
            Win32.SendMessageW hWnd, 178, 0, VarPtr(area(0))                                     ' EM_GETRECT
            X = area(0): Y = PlaceIn(r, 16) + High
        Else
            X = PlaceIn(r, 0) + w: Y = PlaceIn(r, 16)
        End If
        Exit Sub
    End If
    Measure hWnd, StrPtr(c), w, High
    If At = 0 And Win32.GetWindowTextLengthW(hWnd) = 0 Then
        Win32.SendMessageW hWnd, 178, 0, VarPtr(area(0))
        X = area(0): Y = area(1)
    Else
        r = Win32.SendMessageW(hWnd, 214, At, 0)
        X = PlaceIn(r, 0): Y = PlaceIn(r, 16)
    End If
End Sub

' The place between two characters that is nearest to a place in the window. (Windows tells only the last 16 bits of it.)
Private Function CharAt(ByVal hWnd As LongLong, ByVal X As Long, ByVal Y As Long) As Long
    Dim r(0 To 3) As Long, top As Long
    Win32.GetClientRect hWnd, VarPtr(r(0))
    If X < 0 Then X = 0
    If Y < 0 Then Y = 0
    If X >= r(2) Then X = r(2) - 1
    If Y >= r(3) Then Y = r(3) - 1
    CharAt = Win32.SendMessageW(hWnd, 215, 0, (Y And 65535) * 65536^ Or (X And 65535)) And 65535       ' EM_CHARFROMPOS
    top = Win32.SendMessageW(hWnd, 206, 0, 0)                                                    ' EM_GETFIRSTVISIBLELINE
    If (Win32.GetWindowLongPtrW(hWnd, -16) And 4) <> 0 Then top = Win32.SendMessageW(hWnd, 187, top, 0)     ' ES_MULTILINE; EM_LINEINDEX
    If top > 0 Then
        CharAt = CharAt + (top And Not 65535)
        If CharAt < top - 32768 Then CharAt = CharAt + 65536
    End If
End Function

' Whether a place is on the selected text (from mFirst to mLast).
Private Function OnSelection(ByVal hWnd As LongLong, ByVal X As Long, ByVal Y As Long) As Boolean
    Dim n As Long, a As Long, b As Long, high As Long
    n = CharAt(hWnd, X, Y)
    If n < mFirst Or n > mLast Then Exit Function
    PlaceOf hWnd, n, a, b, high
    If Y >= b + high Then Exit Function
    If n = mFirst And X < a Then Exit Function
    If n = mLast And X >= a Then Exit Function
    ' (behind the end of a line within it there is nothing)
    If X > a + 3 Then PlaceOf hWnd, n + 1, a, b, high: If X >= a And n + 1 <= mLast And Y < b Then Exit Function
    OnSelection = True
End Function

' ---------------------------------------------------------------- dragging

' OLEDrag, or an automatic source: From's data goes with the mouse until it is dropped or the drag is given up. Held: what an automatic source has; Empty:
' the program says in OLEStartDrag what there is.
Public Sub DragCarry(ByVal From As Visual, ByVal Held As Variant, ByVal Allowed As Long)
    Dim d As DataObject, effect As Long, i As Long, v As Visual, own As Boolean
    If Not mFrom Is Nothing Then Exit Sub
#If GtkControls Then
    If From.IsAway Then Exit Sub
#Else
    If From.FormOf() Is Nothing Then Exit Sub
#End If
    Set d = New DataObject
    Set mData = d
    Set mFrom = From
    d.Mode = 1
    own = Not IsEmpty(Held)
    If IsArray(Held) Then
        For i = 0 To UBound(Held): d.Files.Add Held(i): Next
    ElseIf own Then
        d.SetData Held
    End If
    From.RaiseOleStart d, Allowed
    d.Mode = 0
#If GtkControls Then
    If d.FormatCount = 0 Or (Allowed And 7) = 0 Or From.IsAway Then LetGo: Exit Sub
    If TypeOf From Is GtkOleFace Then CarryGtk From, d, own, Allowed: Exit Sub
#Else
    If d.FormatCount = 0 Or (Allowed And 7) = 0 Or From.FormOf() Is Nothing Then LetGo: Exit Sub
#End If
    ' whoever has the mouse now hears nothing of the button any more
    DragCount = DragCount + 1
    Set v = VisualOf(Win32.GetCapture())
    If Not v Is Nothing Then v.PressGone
    Win32.SetCapture MainWindow                           ' (when that is given back, Windows says where the mouse is)
    Win32.ReleaseCapture
    mHeldKey = 0
    If Win32.GetKeyState(1) < 0 Then
        mHeldKey = 1
    ElseIf Win32.GetKeyState(2) < 0 Then
        mHeldKey = 2
    ElseIf Win32.GetKeyState(4) < 0 Then
        mHeldKey = 16
    End If
    mMovedItself = False
    effect = OleDrag.CarryData(d, Allowed And 7)
    If own And effect = 2 And Not mMovedItself And Not From.FormOf() Is Nothing Then TakeAway From
    LetGo
    If Not From.FormOf() Is Nothing Then From.RaiseOleComplete effect
End Sub

#If GtkControls Then
' The same for one that GTK draws.
Private Sub CarryGtk(ByVal From As GtkOleFace, ByVal D As DataObject, ByVal Own As Boolean, ByVal Allowed As Long)
    Dim effect As Long
    mMovedItself = False
    mHeldKey = GtkCarryBegins(From)
    effect = OleDrag.CarryData(D, Allowed And 7)
    GtkCarryEnds mHeldKey
    If Own And effect = 2 And Not mMovedItself Then From.TakenAway
    LetGo
    If Not From.IsAway Then From.RaiseOleComplete effect
End Sub
#End If

Private Sub LetGo()
    mData.Mode = 0
    Set mData = Nothing
    Set mFrom = Nothing
End Sub

' What the user dragged was moved: it is not here any more.
Private Sub TakeAway(ByVal From As Visual)
    Dim c As Control
    If mEdit <> 0 Then
        Win32.SendMessageW mEdit, 177, mFirst, mLast                                             ' EM_SETSEL
        Win32.SendMessageW mEdit, 194, 1, StrPtr("" & vbNullChar)                                ' EM_REPLACESEL
    End If
    If Not TypeOf From Is Control Then Exit Sub
    Set c = From
    If c.OleKind = 3 Then c.OleTaken
    If c.OleKind = 4 Then Set c.OlePicture = Nothing
End Sub

' The source has promised something that is wanted now: its OLESetData gives it.
Public Sub DragAsks(ByVal Code As Long)
    If mData Is Nothing Then FormError 676
    mData.Mode = 1
    mFrom.RaiseOleSet mData, FormatGiven(Code)
    If Not mData Is Nothing Then mData.Mode = 0
End Sub

' Whether the drag goes on, after the keys or buttons (Keys: MK_...) have changed: 0 it does, 1 it is given up, 2 it is dropped. Esc or
' another button gives it up; the button that holds it goes up: it is dropped. Dragged without a button: the next one that goes down and
' up drops it.
Public Function DragGoesOn(ByVal Escape As Boolean, ByVal Keys As Long) As Long
    Dim b As Long
    b = Keys And 19                                       ' MK_LBUTTON, MK_RBUTTON, MK_MBUTTON
    DragGoesOn = 1
    If Escape Then Exit Function
#If GtkControls Then
    If mFrom.IsAway Then Exit Function
#Else
    If mFrom.FormOf() Is Nothing Then Exit Function
#End If
    If mHeldKey = 0 Then mHeldKey = b: DragGoesOn = 0: Exit Function
    If (b And Not mHeldKey) <> 0 Then Exit Function
    If b = 0 Then DragGoesOn = 2 Else DragGoesOn = 0
End Function

' What would be done with it now. The source may show its own pointer; False: the usual one is to be shown.
Public Function DragShowsOwn(ByVal Effect As Long) As Boolean
    Dim usual As Boolean, p As Long, i As StdPicture
    usual = True
#If GtkControls Then
    If mFrom.IsAway Then Exit Function
#Else
    If mFrom.FormOf() Is Nothing Then Exit Function
#End If
    mFrom.RaiseOleFeed Effect, usual
    If usual Then Exit Function
    DragShowsOwn = True
    p = ScreenPointer: If ProjectCarried Then Set i = ScreenIconNow() Else Set i = ScreenIcon
    If p = 0 Then p = mFrom.PointerNow: Set i = mFrom.IconNow
#If GtkControls Then
#If Win32 Then
#Else
    If GtkCarrying Then GtkOwnPointer p, i: Exit Function
#End If
#End If
    If p = 99 Then
        If Not i Is Nothing Then If Not i.IsEmpty Then Win32.SetCursor i.Handle
    ElseIf p = 0 Then
        Win32.SetCursor Win32.LoadCursorW(0, 32512)
    Else
        Win32.SetCursor CursorOf(p)
    End If
End Function

' ---------------------------------------------------------------- something is dragged over this program

' The form or control at a place of the screen; none while its form cannot be used (another one is shown modally).
Private Function TargetAt(P() As Long) As Visual
    Dim v As Visual
#If GtkControls Then
    Set TargetAt = GtkFaceAt(P(0), P(1))
    If Not TargetAt Is Nothing Then Exit Function
#End If
    Set v = Drags.Beneath(P)
    If v Is Nothing Then Exit Function
    If Win32.IsWindowEnabled(v.FormOf().TopForm.Handle) = 0 Then Exit Function
    Set TargetAt = v
End Function

' The mouse is at a place of the screen (Place: x and y). Drops: it is dropped there. Effect: what the source allows, and becomes what is done.
Public Sub DragHovers(ByVal Place As LongLong, ByVal Keys As Long, ByVal Effect As LongLong, ByVal Drops As Boolean)
    Dim p(0 To 1) As Long, q(0 To 1) As Long, v As Visual, e As Long, may As Long, state As Long, d As DataObject
    MemLongLong(VarPtr(p(0))) = Place
    mKeys = Keys
    may = MemLong(Effect)
    MemLong(Effect) = 0
    Set d = mSeen
    If d Is Nothing Then Exit Sub
    Set v = TargetAt(p)
    state = 2
    If Not v Is mOver Then
        state = 0
        Leave
        If Not mSeen Is d Then Exit Sub
        Set mOver = v
    End If
    If v Is Nothing Then Exit Sub
    e = may
#If GtkControls Then
    Select Case v.DropMode
#Else
    Select Case v.OLEDropMode
#End If
    Case 0
        Exit Sub
    Case 1
        q(0) = p(0): q(1) = p(1)
        v.FromScreen q
        mX = v.MouseX(q(0)): mY = v.MouseY(q(1))
        If Drops Then v.RaiseOleDrop d, e, ButtonsOf(Keys), ShiftOf(Keys), mX, mY Else v.RaiseOleOver d, e, ButtonsOf(Keys), ShiftOf(Keys), mX, mY, state
        If Not Drops Then e = e And (may Or &H80000000)
    Case 2
        e = Automatic(v, d, p, Keys, may, Drops)
    End Select
    MemLong(Effect) = e
End Sub

' It is not over mOver any more.
Private Sub Leave()
    Dim v As Visual, e As Long
    HideMark
    Set v = mOver
    Set mOver = Nothing
    If v Is Nothing Then Exit Sub
#If GtkControls Then
    If v.DropMode = 1 And Not v.IsAway Then v.RaiseOleOver mSeen, e, ButtonsOf(mKeys), ShiftOf(mKeys), 0, 0, 1
#Else
    If v.OLEDropMode = 1 And Not v.FormOf() Is Nothing Then v.RaiseOleOver mSeen, e, ButtonsOf(mKeys), ShiftOf(mKeys), 0, 0, 1
#End If
End Sub

' The mouse comes with something: Data is the system's name for it.
Public Sub DragEnters(ByVal Data As LongLong)
    DragLeaves
    Set mSeen = New DataObject
    mSeen.ReadFrom Data, mData                            ' (mData: this program drags it itself)
End Sub

' It goes away, or all is over.
Public Sub DragLeaves()
    Leave
    If Not mSeen Is Nothing Then mSeen.Finish
    Set mSeen = Nothing
End Sub

Public Sub DragDrops(ByVal Data As LongLong, ByVal Place As LongLong, ByVal Keys As Long, ByVal Effect As LongLong)
    If Not mSeen Is Nothing Then mSeen.ReadFrom Data, mData
    DragHovers Place, Keys, Effect, True
    HideMark
    Set mOver = Nothing
    DragLeaves
End Sub

Private Function ButtonsOf(ByVal Keys As Long) As Integer
    ButtonsOf = (Keys And 3) Or (Keys And 16) \ 4
End Function

Private Function ShiftOf(ByVal Keys As Long) As Integer
    ShiftOf = (Keys And 12) \ 4 Or (Keys And 32) \ 8
End Function

' OLEDropMode 2: a text box takes text, a picture box and an image take a picture, without any event. What is done with it.
Private Function Automatic(ByVal V As Visual, ByVal D As DataObject, P() As Long, ByVal Keys As Long, ByVal May As Long, ByVal Drops As Boolean) As Long
    Dim c As Control, h As LongLong, q(0 To 1) As Long, n As Long, k As Long
#If GtkControls Then
    Dim f As GtkOleFace
    If TypeOf V Is GtkOleFace Then
        Set f = V
        Automatic = f.DropsItself(D, P, Keys, May, Drops, V Is mFrom, mMovedItself)
        Exit Function
    End If
#End If
    Set c = V
    h = c.Handle
    If c.OleKind = 5 Then
        Automatic = c.OleDropped(D.Foreign, Keys, May, Drops)
        If Automatic <> 0 And Not Drops Then ShowFrame c Else HideMark
        Exit Function
    End If
    If c.OleKind = 1 Then
        If Not D.Has(1) Then HideMark: Exit Function
        If (Win32.GetWindowLongPtrW(h, -16) And 2048) <> 0 Then HideMark: Exit Function           ' ES_READONLY
    Else
        If mFrom Is V Then HideMark: Exit Function
        k = PictureIn(D)
        If k = 0 Then HideMark: Exit Function
    End If
    If (Keys And 8) <> 0 And (May And 1) <> 0 Or (May And 2) = 0 Then Automatic = May And 1 Else Automatic = 2
    If Automatic = 0 Then HideMark: Exit Function
    If c.OleKind <> 1 Then
        If Not Drops Then ShowFrame c: Exit Function
        HideMark
        Set c.OlePicture = D.GetData(k)
        Exit Function
    End If
    q(0) = P(0): q(1) = P(1)
    Win32.ScreenToClient h, VarPtr(q(0))
    n = CharAt(h, q(0), q(1))
    If h = mEdit And n >= mFirst And n <= mLast Then                                             ' (on itself)
        If Drops Then Automatic = 0
        HideMark
        Exit Function
    End If
    If Not Drops Then ShowBar h, n: Exit Function
    HideMark
    If V.FormOf().MayLeave(c) Then Win32.SetFocus h
    If h = mEdit And Automatic = 2 Then MoveWithin h, n Else Insert h, n, n, D.GetData(1)
End Function

Private Function PictureIn(ByVal D As DataObject) As Long
    If D.Has(14) Then PictureIn = 14
    If D.Has(3) Then PictureIn = 3
    If D.Has(2) Then PictureIn = 2
    If D.Has(8) Then PictureIn = 8
End Function

' Text goes in the place of the characters from First to Last, as far as there is room, and is selected.
Private Sub Insert(ByVal hWnd As LongLong, ByVal First As Long, ByVal Last As Long, ByVal Text As String)
    Dim n As LongLong, room As LongLong
    n = Win32.GetWindowTextLengthW(hWnd)
    room = Win32.SendMessageW(hWnd, 213, 0, 0) - n + (Last - First)                              ' EM_GETLIMITTEXT
    If room < 0 Then room = 0
    Text = Strings.Left$(Text, room)
    Win32.SendMessageW hWnd, 177, First, Last
    Win32.SendMessageW hWnd, 194, 1, StrPtr(Text & "")
    n = Win32.GetWindowTextLengthW(hWnd) - n + (Last - First)
    Win32.SendMessageW hWnd, 177, First, First + n
End Sub

' The dragged text goes to another place in its own text box: one step, that Undo takes back whole.
Private Sub MoveWithin(ByVal hWnd As LongLong, ByVal At As Long)
    Dim s As String, n As Long
    s = EditText(hWnd, mFirst, mLast): n = mLast - mFirst
    If At < mFirst Then
        Insert hWnd, At, mLast, s & EditText(hWnd, At, mFirst)
        Win32.SendMessageW hWnd, 177, At, At + n
    Else
        Insert hWnd, mFirst, At, EditText(hWnd, mLast, At) & s
        Win32.SendMessageW hWnd, 177, At - n, At
    End If
    mMovedItself = True
End Sub

' ---------------------------------------------------------------- where it would go

Private Sub ShowBar(ByVal hWnd As LongLong, ByVal At As Long)
    Dim x As Long, y As Long, h As Long
    PlaceOf hWnd, At, x, y, h
    ShowMark hWnd, x, y, x + 1, y + h, False
End Sub

Private Sub ShowFrame(ByVal C As Control)
    Dim r(0 To 3) As Long, b As Visual
    If C.Handle <> 0 Then
        Win32.GetClientRect C.Handle, VarPtr(r(0))
        ShowMark C.Handle, 0, 0, r(2), r(3), True
    Else
        Set b = C.BoxOf()
        r(0) = ToPixels(C.TwipsLeft): r(1) = ToPixels(C.TwipsTop)
        ShowMark b.Ground, r(0), r(1), r(0) + ToPixels(C.TwipsWidth), r(1) + ToPixels(C.TwipsHeight), True
    End If
End Sub

Private Sub ShowMark(ByVal hWnd As LongLong, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Frame As Boolean)
    If hWnd = mMark And X1 = mMarkAt(0) And Y1 = mMarkAt(1) And X2 = mMarkAt(2) And Y2 = mMarkAt(3) Then Exit Sub
    HideMark
    mMark = hWnd: mMarkFrame = Frame
    mMarkAt(0) = X1: mMarkAt(1) = Y1: mMarkAt(2) = X2: mMarkAt(3) = Y2
    Win32.UpdateWindow hWnd
    Invert
End Sub

Private Sub HideMark()
    Dim h As LongLong
#If GtkControls Then
    GtkHideMark
#End If
    h = mMark
    If h = 0 Then Exit Sub
    mMark = 0
    Win32.InvalidateRect h, VarPtr(mMarkAt(0)), 1
    Win32.UpdateWindow h
End Sub

Private Sub Invert()
    Dim dc As LongLong, r(0 To 3) As Long, i As Long
    dc = Win32.GetDC(mMark)
    If Not mMarkFrame Then
        InvertPart dc, mMarkAt
    Else
        For i = 0 To 3
            r(0) = mMarkAt(0): r(1) = mMarkAt(1): r(2) = mMarkAt(2): r(3) = mMarkAt(3)
            If i = 0 Then r(3) = r(1) + 1
            If i = 1 Then r(1) = r(3) - 1
            If i > 1 Then r(1) = r(1) + 1: r(3) = r(3) - 1
            If i = 2 Then r(2) = r(0) + 1
            If i = 3 Then r(0) = r(2) - 1
            InvertPart dc, r
        Next
    End If
    Win32.ReleaseDC mMark, dc
End Sub

Private Sub InvertPart(ByVal Dc As LongLong, R() As Long)
    Win32.BitBlt Dc, R(0), R(1), R(2) - R(0), R(3) - R(1), 0, 0, 0, &H550009                    ' DSTINVERT
End Sub
