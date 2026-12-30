VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TextBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "HideSelection MultiLine ScrollBars"
' VB6's TextBox (vb6-lang/21-controls-a.md "TextBox"): Windows' edit control.
Option Explicit
Inherits Control
Shows DataSource DataField DataMember DataChanged DataFormat
Shows LinkTopic LinkItem LinkMode LinkTimeout LinkExecute LinkPoke LinkRequest LinkSend

Public Event Change()
Public Event LinkOpen(Cancel As Integer)
Public Event LinkClose()
Public Event LinkError(LinkErr As Integer)
Public Event LinkNotify()
' (VB6 has none of these.) The user asks for it by key or menu; and the text was scrolled.
Public Event Cut(Cancel As Boolean)
Public Event Copy(Cancel As Boolean)
Public Event Paste(Cancel As Boolean)
Public Event Undo(Cancel As Boolean)
Public Event Scroll()

Private mText As String           ' until there is a window
Private mAlign As Long
Private mBorder As Long
Private mMulti As Boolean
Private mBars As Long
Private mHideSel As Boolean
Private mLocked As Boolean
Private mMax As Long
Private mSecret As String         ' PasswordChar
Private mQuiet As Boolean         ' the text is being set by code
Private mMaking As Boolean        ' its window is being made

Friend Sub Reset()
    ResetShared vbWindowText, vbWindowBackground
    mText = "": mAlign = 0: mBorder = 1: mMulti = False: mBars = 0: mHideSel = True: mLocked = False: mMax = 0: mSecret = ""
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As TextBox
    CopyControl Other
    Set o = Other
    mText = o.Text: mAlign = o.Alignment: mBorder = o.BorderStyle: mMulti = o.MultiLine: mBars = o.ScrollBars
    mHideSel = o.HideSelection: mLocked = o.Locked: mMax = o.MaxLength: mSecret = o.PasswordChar
End Sub

Friend Sub LinkSays(ByVal What As Long, ByVal Number As Integer, ByRef Cancel As Integer)
    Select Case What
    Case 1: RaiseEvent LinkOpen(Cancel)
    Case 2: RaiseEvent LinkClose
    Case 3: RaiseEvent LinkError(Number)
    Case 4: RaiseEvent LinkNotify
    End Select
End Sub

Friend Property Get BoundValue() As Variant
    BoundValue = TextNow()
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Text = TextOfField(NewValue)
End Property

Friend Property Get OleKind() As Long
    OleKind = 1
End Property

Friend Property Get ColorsFollow() As Boolean
End Property

Friend Property Get SideStyles() As Long
    If Not mMaking Then SideStyles = &H6000
End Property

Friend Sub Build()
    Dim style As Long, ex As Long
    style = &H100C0                                           ' WS_TABSTOP, ES_AUTOHSCROLL, ES_AUTOVSCROLL
    If mAlign = 1 Then style = style Or 2                     ' ES_RIGHT
    If mAlign = 2 Then style = style Or 1                     ' ES_CENTER
    If mMulti Then
        style = style Or 4                                    ' ES_MULTILINE
        If (mBars And 1) <> 0 Then style = style Or &H100000 Else style = style And Not 128
    End If
    If mMulti And (mBars And 2) <> 0 Then style = style Or &H200000
    If mSecret <> "" And Not mMulti Then style = style Or 32  ' ES_PASSWORD
    If Not mHideSel Then style = style Or 256
    If mLocked Then style = style Or 2048
    If mBorder = 1 Then If OwnAppearance = 1 Then ex = 512 Else style = style Or &H800000        ' WS_EX_CLIENTEDGE, WS_BORDER
    mQuiet = True
    mMaking = True                                            ' Windows gives a text box made from right to left no bar below
    MakeNative Win32.EditClass(), style, ex, mText
    mMaking = False
    If OwnRight Then TurnWindow
    Win32.SendMessageW Handle, 197, mMax, 0                   ' EM_SETLIMITTEXT
    Win32.SendMessageW Handle, 211, 3, 0                      ' EM_SETMARGINS: none, whatever the font
    If mSecret <> "" Then Win32.SendMessageW Handle, 204, AscW(mSecret) And 65535, 0
    mQuiet = False
    mText = ""
End Sub

Friend Sub LooksChanged()
    If Handle = 0 Then Exit Sub
    Win32.SendMessageW Handle, 48, OwnFont.Handle(), 1
    Win32.SendMessageW Handle, 211, 3, 0
    Win32.InvalidateRect Handle, 0, 1
End Sub

Friend Sub Notify(ByVal Code As Long)
    If Code = 768 And Not mQuiet Then Altered: RaiseEvent Change       ' EN_CHANGE
End Sub

' Cut, Copy, Paste, Undo: True when the program does not want it.
Private Function Refused(ByVal Msg As Long) As Boolean
    Select Case Msg
    Case 768: If [@Handled]("TextBox", "Cut") Then RaiseEvent Cut(Refused)                  ' WM_CUT
    Case 769: If [@Handled]("TextBox", "Copy") Then If Not mCutting Then RaiseEvent Copy(Refused)                ' WM_COPY
    Case 770: If [@Handled]("TextBox", "Paste") Then RaiseEvent Paste(Refused)              ' WM_PASTE
    Case 199, 772: If [@Handled]("TextBox", "Undo") Then RaiseEvent Undo(Refused)           ' EM_UNDO, WM_UNDO
    End Select
    If Handle = 0 Then Refused = True
End Function

' The first line that is seen (without MultiLine: the first character), and how far the text is moved aside.
Private Sub ViewNow(ByRef First As LongLong, ByRef Aside As LongLong)
    Dim at As LongLong
    First = Win32.CallWindowProcW(NativeProc, Handle, 206, 0, 0)                            ' EM_GETFIRSTVISIBLELINE
    Aside = -1
    If Not mMulti Or mAlign <> 0 Then Exit Sub
    at = Win32.CallWindowProcW(NativeProc, Handle, 187, First, 0)                           ' EM_LINEINDEX
    at = Win32.CallWindowProcW(NativeProc, Handle, 214, at, 0)                              ' EM_POSFROMCHAR
    If (at And &HFFFFFFFF^) <> &HFFFFFFFF^ Then Aside = at And 65535
End Sub

' A message that may scroll the text.
Private Function MayScroll(ByVal Msg As Long) As Boolean
    Select Case Msg
    Case 5, 12, 177, 181 To 183, 194, 199, 256 To 262, 275 To 277, 512 To 522, 526, 768 To 772: MayScroll = True
    End Select
End Function

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim a As LongLong, b As LongLong, a1 As LongLong, b1 As LongLong
    If Refused(Msg) Then OnMessage = True: Exit Function
    If [@Handled]("TextBox", "Scroll") Then
        If Not mWatching And MayScroll(Msg) Then
            ViewNow a, b
            mWatching = True
            OnMessage = TextMessage(Msg, W, L, Result)
            If Not OnMessage And Handle <> 0 Then Result = Win32.CallWindowProcW(NativeProc, Handle, Msg, W, L)
            mWatching = False
            OnMessage = True
            If Handle = 0 Then Exit Function
            ViewNow a1, b1
            If a <> a1 Or (b <> b1 And b >= 0 And b1 >= 0) Then RaiseEvent Scroll
            Exit Function
        End If
    End If
    OnMessage = TextMessage(Msg, W, L, Result)
End Function

Private mWatching As Boolean      ' in OnMessage: Scroll comes when it is done
Private mCutting As Boolean

Private Function TextMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    If Msg = 768 Then
        ' (Windows' own copies by WM_COPY then: that is no Copy that the user asks for)
        mCutting = True
        Result = Win32.CallWindowProcW(NativeProc, Handle, Msg, W, L)
        mCutting = False
        TextMessage = True
        Exit Function
    End If
    TextMessage = NativeMessage(Msg, W, L, Result)
    If Msg = 514 And Not TextMessage Then
        ' Click comes after MouseUp; none after a double click, or outside
        Result = Win32.CallWindowProcW(NativeProc, Handle, Msg, W, L)
        TextMessage = True
        If mClicks And Inside(L) Then RaiseClick
    End If
    If Msg = 513 Then mClicks = True
    If Msg = 515 Then mClicks = False
End Function

Private mClicks As Boolean

Private Function Inside(ByVal L As LongLong) As Boolean
    Dim r(0 To 3) As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    Inside = PlaceIn(L, 0) >= 0 And PlaceIn(L, 0) < r(2) And PlaceIn(L, 16) >= 0 And PlaceIn(L, 16) < r(3)
End Function

Private Function TextNow() As String
    Dim n As LongLong, s As LongLong
    If Handle = 0 Then TextNow = mText: Exit Function
    n = Win32.GetWindowTextLengthW(Handle)
    If n = 0 Then Exit Function
    s = StrAlloc(n * 2)
    n = Win32.GetWindowTextW(Handle, s, n + 1)
    TextNow = Strings.Left$(StrTake(s), n)
End Function

' ---------------------------------------------------------------- the members

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Ready
    Text = TextNow()
End Property

Public Property Let Text(ByVal NewText As String)
    Ready
    If Handle = 0 Then mText = NewText: Exit Property
    If mMax > 0 Then NewText = Strings.Left$(NewText, mMax)
    If NewText = TextNow() Then Exit Property
    mQuiet = True
    Win32.SetWindowTextW Handle, StrPtr(NewText & "")
    mQuiet = False
    Altered
    RaiseEvent Change
End Property

Public Property Get SelStart() As LongLong
    Dim a As Long, b As Long
    Ready
    If Handle <> 0 Then Win32.SendMessageW Handle, 176, VarPtr(a), VarPtr(b)      ' EM_GETSEL
    SelStart = a
End Property

Public Property Let SelStart(ByVal NewStart As LongLong)
    Ready
    If NewStart < 0 Then RaiseNumber 380
    If NewStart > Win32.GetWindowTextLengthW(Handle) Then NewStart = Win32.GetWindowTextLengthW(Handle)
    Win32.SendMessageW Handle, 177, NewStart, NewStart                            ' EM_SETSEL
    Win32.SendMessageW Handle, 183, 0, 0                                          ' EM_SCROLLCARET
End Property

Public Property Get SelLength() As LongLong
    Dim a As Long, b As Long
    Ready
    If Handle <> 0 Then Win32.SendMessageW Handle, 176, VarPtr(a), VarPtr(b)
    SelLength = b - a
End Property

Public Property Let SelLength(ByVal NewLength As LongLong)
    Dim a As LongLong, n As LongLong
    Ready
    If NewLength < 0 Then RaiseNumber 380
    a = SelStart
    n = Win32.GetWindowTextLengthW(Handle)
    If NewLength > n - a Then NewLength = n - a
    Win32.SendMessageW Handle, 177, a, a + NewLength
End Property

Public Property Get SelText() As String
    Ready
    SelText = Mid$(TextNow(), SelStart + 1, SelLength)
End Property

Public Property Let SelText(ByVal NewText As String)
    Dim room As LongLong
    Ready
    If mMax > 0 Then
        room = mMax - Win32.GetWindowTextLengthW(Handle) + SelLength
        If room < 0 Then room = 0
        NewText = Strings.Left$(NewText, room)
    End If
    If NewText = "" And SelLength = 0 Then Exit Property
    mQuiet = True
    Win32.SendMessageW Handle, 194, 1, StrPtr(NewText & "")                       ' EM_REPLACESEL
    mQuiet = False
    Altered
    RaiseEvent Change
End Property

Public Property Get Alignment() As Integer
    Ready
    Alignment = mAlign
End Property

Public Property Let Alignment(ByVal NewAlignment As Integer)
    Dim style As LongLong
    Ready
    If NewAlignment < 0 Or NewAlignment > 2 Then RaiseNumber 380
    mAlign = NewAlignment
    If Handle = 0 Then Exit Property
    style = Win32.GetWindowLongPtrW(Handle, -16) And Not 3
    Win32.SetWindowLongPtrW Handle, -16, style Or Choose(mAlign + 1, 0, 2, 1)
    Win32.InvalidateRect Handle, 0, 1
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBorder = NewStyle
    If Handle = 0 Then Exit Property
    If OwnAppearance = 1 Then
        Win32.SetWindowLongPtrW Handle, -20, IIf(mBorder = 1, 512, 0) Or SideNow()
    Else
        Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not &H800000) Or IIf(mBorder = 1, &H800000, 0)
    End If
    Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 55              ' SWP_FRAMECHANGED and nothing else
End Property

Public Property Get MultiLine() As Boolean
    Ready
    MultiLine = mMulti
End Property

Friend Property Let MultiLine(ByVal NewMulti As Boolean)
    mMulti = NewMulti
End Property

Public Property Get ScrollBars() As Integer
    Ready
    ScrollBars = mBars
End Property

Friend Property Let ScrollBars(ByVal NewBars As Integer)
    mBars = NewBars
End Property

Public Property Get HideSelection() As Boolean
    Ready
    HideSelection = mHideSel
End Property

Friend Property Let HideSelection(ByVal NewHide As Boolean)
    mHideSel = NewHide
End Property

Public Property Get Locked() As Boolean
    Ready
    Locked = mLocked
End Property

Public Property Let Locked(ByVal NewLocked As Boolean)
    Ready
    mLocked = NewLocked
    If Handle <> 0 Then Win32.SendMessageW Handle, 207, -CLng(mLocked), 0         ' EM_SETREADONLY
End Property

Public Property Get MaxLength() As LongLong
    Ready
    MaxLength = mMax
End Property

Public Property Let MaxLength(ByVal NewLength As LongLong)
    Ready
    If NewLength < 0 Or NewLength > 2147483647 Then RaiseNumber 380
    mMax = NewLength
    If Handle <> 0 Then Win32.SendMessageW Handle, 197, mMax, 0
End Property

Public Property Get PasswordChar() As String
    Ready
    PasswordChar = mSecret
End Property

Public Property Let PasswordChar(ByVal NewChar As String)
    Ready
    If Len(NewChar) > 1 Then RaiseNumber 380
    mSecret = NewChar
    If Handle = 0 Then Exit Property
    If mSecret = "" Then Win32.SendMessageW Handle, 204, 0, 0 Else Win32.SendMessageW Handle, 204, AscW(mSecret) And 65535, 0
    Win32.InvalidateRect Handle, 0, 1
End Property
