VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Button"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "Style"
' What CommandButton, CheckBox and OptionButton share: a caption, and with Style 1 pictures (vb6-lang/21-controls-a.md).
Option Explicit
Inherits Control
Hides OLEDragMode

Private mCaption As String
Private mThick As Boolean         ' it has the thick border
Private mStyle As Long            ' 1: UBE draws it, with pictures and a BackColor
Private mPicture As StdPicture
Private mDown As StdPicture       ' DownPicture
Private mOff As StdPicture        ' DisabledPicture
Private mMask As Long             ' MaskColor
Private mMasked As Boolean        ' UseMaskColor

Friend Sub ResetButton()
    ResetShared vbButtonText, vbButtonFace
    mCaption = "": mThick = False: mStyle = 0: mMask = &HC0C0C0: mMasked = False
    Set mPicture = NoPicture(): Set mDown = mPicture: Set mOff = mPicture
End Sub

Friend Sub CopyButton(ByVal Other As Control)
    Dim o As Button
    CopyControl Other
    Set o = Other
    mCaption = o.Caption: mStyle = o.Style: mMask = o.MaskColor: mMasked = o.UseMaskColor
    Set mPicture = o.Picture: Set mDown = o.DownPicture: Set mOff = o.DisabledPicture
End Sub

Friend Property Get ColorsFollow() As Boolean
End Property

Friend Property Get SideStyles() As Long
    SideStyles = &H2000
End Property

' Its window: Kind is Windows' style for it when UBE does not draw it.
Friend Sub MakeButton(ByVal Kind As Long)
    MakeNative Win32.ButtonClass(), &H10000 Or IIf(mStyle = 1, 11, &H2000 Or Kind), 0, mCaption       ' WS_TABSTOP; BS_OWNERDRAW or BS_MULTILINE
End Sub

' It stays down (a CheckBox or OptionButton that is on).
Friend Property Get IsSet() As Boolean
End Property

Friend Property Get ArrowsMove() As Boolean
    ArrowsMove = True
End Property

Friend Function AccessText() As String
    AccessText = mCaption
End Function

' Alone: no other control of the form has the same letter. With several the letter only goes from one to the next.
Friend Sub AccessPressed(ByVal Alone As Boolean)
    Win32.SetFocus Handle
    If Alone Then Press
End Sub

Friend Sub Notify(ByVal Code As Long)
    If Code = 0 Then Press                         ' BN_CLICKED
End Sub

' Its window's style changed.
Private Sub Restyle(ByVal Bit As Long, ByVal Yes As Boolean)
    If Handle = 0 Or mStyle = 1 Then Exit Sub
    Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not CLngLng(Bit)) Or IIf(Yes, Bit, 0)
    Again
End Sub

' Another Alignment and Appearance of a CheckBox or OptionButton.
Friend Sub SideChanged(ByVal Side As Long)
    Restyle 32, Side = 1                           ' BS_LEFTTEXT
End Sub

Friend Sub FlatChanged()
    Restyle &H8000&, OwnAppearance = 0             ' BS_FLAT
End Sub

' The thick border of the button that Enter would press.
Friend Sub ShowDefault(ByVal Thick As Boolean)
    If Handle = 0 Or Thick = mThick Then Exit Sub
    If Not TakesEnter Then Exit Sub
    mThick = Thick
    If mStyle = 1 Then Again: Exit Sub
    Win32.SendMessageW Handle, 244, &H2000 Or -CLng(Thick), 1                             ' BM_SETSTYLE: BS_DEFPUSHBUTTON
End Sub

' Draws a graphical button. State: 1 it is pressed, 16 it has the focus (DRAWITEMSTRUCT).
Friend Sub DrawFace(ByVal Dc As LongLong, ByVal State As Long, ByVal Item As Long, ByVal Place As LongLong)
    Dim r(0 To 3) As Long, t(0 To 3) As Long, w As Long, h As Long, e As Long, brush As LongLong, old As LongLong, was As Long, flags As Long
    Dim pic As StdPicture, down As Long, high As Long, faded As Boolean, styled As Boolean
    Win32.GetClientRect Handle, VarPtr(r(0))
    w = r(2): h = r(3)
    was = Win32.SaveDC(Dc)
    styled = StylesOn(Handle)
    If styled Then
        Win32.FillRect Dc, VarPtr(r(0)), VisualAt(BoxAddress).BackBrush()
    ElseIf mThick Then
        brush = Win32.CreateSolidBrush(21)                                                 ' (nearly black, as VB6's)
        Win32.FrameRect Dc, VarPtr(r(0)), brush
        Win32.DeleteObject brush
        r(0) = 1: r(1) = 1: r(2) = w - 1: r(3) = h - 1
    End If
    If IsSet() Then State = State Or 1
    down = State And 1
    If Not styled Then
        If IsSet() Then Dither Dc, r Else Win32.FillRect Dc, VarPtr(r(0)), BackBrush()
        Win32.DrawEdge Dc, VarPtr(r(0)), IIf(down = 1, 10, 5), &H100F                      ' EDGE_SUNKEN, EDGE_RAISED; BF_RECT, BF_SOFT
    ElseIf RealColor(OwnBack) = Win32.GetSysColor(15) Then                                 ' COLOR_BTNFACE
        e = IIf(mThick, 5, 1)                                                              ' PBS_DEFAULTED, PBS_NORMAL
        If (Win32.SendMessageW(Handle, 242, 0, 0) And 512) <> 0 Then e = 2                 ' BM_GETSTATE: BST_HOT
        DrawStyled Handle, Dc, "Button", 1, IIf(Not IsOn, 4, IIf(down = 1, 3, e)), VarPtr(r(0))
        down = 0
    Else
        ' (a BackColor of its own)
        Win32.FillRect Dc, VarPtr(r(0)), BackBrush()
        Win32.FrameRect Dc, VarPtr(r(0)), Win32.GetSysColorBrush(IIf(down = 1 Or mThick, 6, 16))        ' COLOR_WINDOWFRAME, COLOR_BTNSHADOW
    End If
    e = 2 + r(0)
    ' the text stands at the bottom, the picture in the middle of what is left; a text alone in the middle of all
    Set pic = mPicture
    If Not IsOn Then
        If mOff.IsEmpty Then faded = True Else Set pic = mOff
    ElseIf down = 1 Then
        If Not mDown.IsEmpty Then Set pic = mDown
    End If
    old = Win32.SelectObject(Dc, OwnFont.Handle())
    flags = 17                                                                             ' DT_CENTER, DT_WORDBREAK
    If OwnRight Then flags = flags Or &H20000                                               ' DT_RTLREADING
    If mCaption <> "" Then
        t(2) = w - 8
        Win32.DrawTextW Dc, StrPtr(mCaption), Len(mCaption), VarPtr(t(0)), flags Or 1024   ' DT_CALCRECT
        high = t(3)
    End If
    If Not pic.IsEmpty Then
        Win32.IntersectClipRect Dc, e, e, w - e, h - e
        pic.DrawOn Dc, e + (w - 2 * e - pic.PixW) \ 2 + down, e + Int((h - 4 - high - e - pic.PixH) / 2) + down, IIf(mMasked, RealColor(mMask), -1), faded
    End If
    If mCaption <> "" Then
        t(0) = 4 + down: t(2) = w - 4 + down
        If pic.IsEmpty Then t(1) = (h - high) \ 2 + down Else t(1) = h - 4 - high + down
        t(3) = t(1) + high
        Win32.SetBkMode Dc, 1                                                              ' TRANSPARENT
        Win32.SetTextColor Dc, IIf(IsOn, RealColor(OwnFore), DimText(RealColor(OwnFore), RealColor(OwnBack)))
        Win32.DrawTextW Dc, StrPtr(mCaption), Len(mCaption), VarPtr(t(0)), flags
    End If
    If (State And 16) <> 0 Then
        r(0) = 4: r(1) = 4: r(2) = w - 4: r(3) = h - 4
        Win32.SetTextColor Dc, 0
        Win32.SetBkColor Dc, RealColor(OwnBack)
        Win32.DrawFocusRect Dc, VarPtr(r(0))
    End If
    Win32.SelectObject Dc, old
    Win32.RestoreDC Dc, was
End Sub

' A check box (3) or option button (2) with today's look and a ForeColor of its own. On: 0, 1, or 2 for a gray one; Side: 1 has the mark at the right.
Friend Function DrawMarked(ByVal Dc As LongLong, ByVal State As Long, ByVal Part As Long, ByVal Checked As Long, ByVal Side As Long) As Boolean
    Dim r(0 To 3) As Long, t(0 To 3) As Long, b(0 To 3) As Long, m As Long, flags As Long, old As LongLong, high As Long, s As Long
    If mStyle = 1 Or RealColor(OwnFore) = Win32.GetSysColor(18) Then Exit Function         ' COLOR_BTNTEXT
    Win32.GetClientRect Handle, VarPtr(r(0))
    m = StyledMark(Handle, Dc, Part)
    s = 1
    If (State And 64) <> 0 Then s = 2
    If (State And 1) <> 0 Then s = 3
    If Not IsOn Then s = 4
    b(0) = IIf(Side = 1, r(2) - m, 0): b(1) = (r(3) - m) \ 2: b(2) = b(0) + m: b(3) = b(1) + m
    DrawStyled Handle, Dc, "Button", Part, s + 4 * Checked, VarPtr(b(0))
    t(0) = IIf(Side = 1, 0, m + 3): t(2) = IIf(Side = 1, r(2) - m - 3, r(2))
    flags = 16                                                                             ' DT_WORDBREAK
    If OwnRight Then flags = flags Or &H20002                                              ' DT_RTLREADING, DT_RIGHT
    If (State And 512) = 0 Then flags = flags Or &H100000                                  ' DT_HIDEPREFIX
    old = Win32.SelectObject(Dc, OwnFont.Handle())
    b(0) = t(0): b(2) = t(2): b(1) = 0: b(3) = 0
    Win32.DrawTextW Dc, StrPtr(mCaption & ""), Len(mCaption), VarPtr(b(0)), flags Or 1024  ' DT_CALCRECT
    high = b(3)
    t(1) = (r(3) - high) \ 2: t(3) = t(1) + high
    Win32.SetBkMode Dc, 1
    Win32.SetTextColor Dc, IIf(IsOn, RealColor(OwnFore), DimText(RealColor(OwnFore), RealColor(OwnBack)))
    Win32.DrawTextW Dc, StrPtr(mCaption & ""), Len(mCaption), VarPtr(t(0)), flags
    If (State And 528) = 528 And mCaption <> "" Then
        If Not OwnRight Then t(2) = b(2) + 1 Else t(0) = t(2) - (b(2) - b(0)) - 1
        t(0) = t(0) - 1
        Win32.DrawFocusRect Dc, VarPtr(t(0))
    End If
    Win32.SelectObject Dc, old
    DrawMarked = True
End Function

' The ground of one that is on: every other pixel is white.
Private Sub Dither(ByVal Dc As LongLong, R() As Long)
    Dim bits(0 To 7) As Integer, i As Long, map As LongLong, brush As LongLong
    For i = 0 To 7
        bits(i) = IIf((i And 1) = 0, &HAA, &H55)
    Next
    map = Win32.CreateBitmap(8, 8, 1, 1, VarPtr(bits(0)))
    brush = Win32.CreatePatternBrush(map)
    Win32.SetTextColor Dc, RealColor(OwnBack)
    Win32.SetBkColor Dc, vbWhite
    Win32.FillRect Dc, VarPtr(R(0)), brush
    Win32.DeleteObject brush
    Win32.DeleteObject map
End Sub

Friend Sub Again()
    If Handle <> 0 Then Win32.InvalidateRect Handle, 0, 1
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    OnMessage = ButtonMessage(Msg, W, L, Result)
End Function

Friend Function ButtonMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim old As LongLong, was As Boolean
    If Msg = 515 Then Msg = 513: ButtonMessage = True  ' a second click counts as one more
    If Msg = 514 Then
        ' Click comes before MouseUp
        old = NativeProc
        was = LeftUp()
        Result = Win32.CallWindowProcW(old, Handle, Msg, W, L)
        If was And Handle <> 0 Then UpAfter W, L, Result
        ButtonMessage = True
        Exit Function
    End If
    If NativeMessage(Msg, W, L, Result) Then ButtonMessage = True: Exit Function
    If ButtonMessage Then Result = Win32.CallWindowProcW(NativeProc, Handle, Msg, W, L)
End Function

Public Property Get Caption() As String
    Ready
    Caption = mCaption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    mCaption = NewCaption
    If Handle <> 0 Then Win32.SetWindowTextW Handle, StrPtr(NewCaption & "")
End Property

Public Property Get Style() As Integer
    Ready
    Style = mStyle
End Property

Friend Property Get OwnStyle() As Long
    OwnStyle = mStyle
End Property

Friend Property Let Style(ByVal NewStyle As Integer)
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mStyle = NewStyle
End Property

Public Property Get Picture() As StdPicture
    Ready
    Set Picture = mPicture
End Property

Public Property Set Picture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mPicture = NoPicture() Else Set mPicture = NewPicture.Still()
    Again
End Property

Public Property Let Picture(ByVal NewPicture As StdPicture)
    Set Picture = NewPicture
End Property

Public Property Get DownPicture() As StdPicture
    Ready
    Set DownPicture = mDown
End Property

Public Property Set DownPicture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mDown = NoPicture() Else Set mDown = NewPicture.Still()
    Again
End Property

Public Property Let DownPicture(ByVal NewPicture As StdPicture)
    Set DownPicture = NewPicture
End Property

Public Property Get DisabledPicture() As StdPicture
    Ready
    Set DisabledPicture = mOff
End Property

Public Property Set DisabledPicture(ByVal NewPicture As StdPicture)
    Ready
    If NewPicture Is Nothing Then Set mOff = NoPicture() Else Set mOff = NewPicture.Still()
    Again
End Property

Public Property Let DisabledPicture(ByVal NewPicture As StdPicture)
    Set DisabledPicture = NewPicture
End Property

Public Property Get MaskColor() As Long
    Ready
    MaskColor = mMask
End Property

Public Property Let MaskColor(ByVal NewColor As Long)
    Ready
    CheckColor NewColor
    mMask = NewColor
    Again
End Property

Public Property Get UseMaskColor() As Boolean
    Ready
    UseMaskColor = mMasked
End Property

Public Property Let UseMaskColor(ByVal NewUse As Boolean)
    Ready
    mMasked = NewUse
    Again
End Property
