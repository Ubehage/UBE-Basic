VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Frame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's Frame (vb6-lang/21-controls-a.md "Frame"): it holds other controls. Windows' group box, that draws the border and the caption;
' the rest is as on a form.
Option Explicit
Inherits Control
Hides OLEDragMode
Hides TabStop CausesValidation SetFocus GotFocus LostFocus KeyDown KeyPress KeyUp Validate

Private mBoard As Board
Private mCaption As String
Private mBorder As Long
Private mClip As Boolean

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mCaption = "": mBorder = 1: mClip = True
    Set mBoard = New Board
    mBoard.Start ObjPtr(Me)
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Frame
    CopyControl Other
    Set o = Other
    mCaption = o.Caption: mBorder = o.BorderStyle: mClip = o.ClipControls
End Sub

Friend Property Get SideStyles() As Long
    SideStyles = &H2000
End Property

Friend Property Get SideKind() As Long
    SideKind = &H200
End Property

Friend Sub Build()
    MakeNative Win32.ButtonClass(), 7& Or IIf(mClip, &H2000000, 0) Or IIf(OwnAppearance = 0, &H8000&, 0), 0, mCaption       ' WS_CLIPCHILDREN, BS_GROUPBOX, BS_FLAT
End Sub

Friend Property Get ColorsFollow() As Boolean
End Property

Friend Property Get StopsTab() As Boolean
End Property

Friend Property Get IsContainer() As Boolean
    IsContainer = True
End Property

Friend Function CanFocus() As Boolean
End Function

Friend Function AccessText() As String
    If mBorder = 1 Then AccessText = mCaption
End Function

' The first control on it gets the focus, else the next one after it.
Friend Sub AccessPressed(ByVal Alone As Boolean)
    Dim done As Boolean
    done = FormOf().FocusInside(Me)
    If Not done Then done = FormOf().FocusNext(Me, False)
End Sub

Friend Sub AppearanceChanged()
    If Handle = 0 Then Exit Sub
    Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not &H8000^) Or IIf(OwnAppearance = 0, &H8000&, 0)
    LooksChanged
End Sub

Friend Function BoxUnder(ByVal X As Long, ByVal Y As Long) As Control
    Set BoxUnder = mBoard.BoxAt(X, Y)
End Function

Friend Sub PressGone()
    mBoard.PressGone
End Sub

Friend Sub BoxGone(ByVal Address As LongLong)
    mBoard.Forget Address
End Sub

Friend Sub PaintFace(ByVal Dc As LongLong)
    If mBorder <> 1 Then Exit Sub
    If StylesOn(Handle) Then DrawBox Dc Else Win32.CallWindowProcW NativeProc, Handle, 792, Dc, 4  ' WM_PRINTCLIENT: PRF_CLIENT
End Sub

' With today's look Windows ignores the ForeColor and the BackColor.
Private Sub DrawBox(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, t(0 To 3) As Long, size As LongLong, old As LongLong, flags As Long, w As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    old = Win32.SelectObject(Dc, OwnFont.Handle())
    Win32.GetTextExtentPoint32W Dc, StrPtr("X"), 1, VarPtr(size)
    flags = &H20                                                                            ' DT_SINGLELINE
    If (Win32.SendMessageW(Handle, 297, 0, 0) And 2) <> 0 Then flags = flags Or &H100000     ' WM_QUERYUISTATE: UISF_HIDEACCEL; DT_HIDEPREFIX
    If OwnRight Then flags = flags Or &H20000                                                ' DT_RTLREADING
    If mCaption <> "" Then Win32.DrawTextW Dc, StrPtr(mCaption), Len(mCaption), VarPtr(t(0)), flags Or 1024
    w = t(2)
    If w > r(2) - 18 Then w = r(2) - 18
    If OwnRight Then t(0) = r(2) - 9 - w Else t(0) = 9
    t(2) = t(0) + w: t(1) = 0: t(3) = size \ 4294967296^
    r(1) = t(3) \ 2
    If mCaption = "" Then t(2) = t(0)
    StyledBox Handle, Dc, IIf(IsOn, 1, 2), VarPtr(r(0)), VarPtr(t(0)), RealColor(OwnBack)
    If mCaption <> "" Then
        Win32.SetBkMode Dc, 1
        Win32.SetTextColor Dc, IIf(IsOn, RealColor(OwnFore), DimText(RealColor(OwnFore), RealColor(OwnBack)))
        Win32.DrawTextW Dc, StrPtr(mCaption), Len(mCaption), VarPtr(t(0)), flags
    End If
    Win32.SelectObject Dc, old
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim r(0 To 3) As Long
    If FormOf() Is Nothing Then Exit Function
    If ForBoard(Msg) Then OnMessage = mBoard.Message(Msg, W, L, Result): Exit Function
    Select Case Msg
    Case 15                                        ' WM_PAINT
        mBoard.Paint
        OnMessage = True
    Case 20                                        ' WM_ERASEBKGND
        Win32.GetClientRect Handle, VarPtr(r(0))
        Win32.FillRect W, VarPtr(r(0)), BackBrush()
        Result = 1
        OnMessage = True
    Case 132                                       ' WM_NCHITTEST: all of it (Windows' group box lets the mouse through)
        Result = 1
        OnMessage = True
    Case Else
        OnMessage = NativeMessage(Msg, W, L, Result)
    End Select
End Function

' ---------------------------------------------------------------- the members

Public Property Get Caption() As String
Attribute Caption.VB_UserMemId = 0
    Ready
    Caption = mCaption
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    mCaption = NewCaption
    If Handle <> 0 Then Win32.SetWindowTextW Handle, StrPtr(NewCaption & ""): Win32.InvalidateRect Handle, 0, 1
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    Ready
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mBorder = NewStyle
    LooksChanged
End Property

Public Property Get ClipControls() As Boolean
    Ready
    ClipControls = mClip
End Property

Public Property Let ClipControls(ByVal NewClip As Boolean)
    Ready
    mClip = NewClip
End Property
