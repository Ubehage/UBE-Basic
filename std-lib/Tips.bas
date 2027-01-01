Attribute VB_Name = "Tips"
' ToolTipText: one window of Windows' own kind shows the text of the control that the mouse rests on.
Option Explicit

Private PerFormThread mTip As LongLong          ' the window
Private PerFormThread mWnd As LongLong          ' the window that the text belongs to now, the control in it, and the text
Private PerFormThread mBox As LongLong
Private PerFormThread mText As String

' Its window is gone, with the one that owned it.
Public Sub TipGone()
    mTip = 0: mText = "": mWnd = 0
End Sub

' A message of the mouse to hWnd, for the control Box with the tip Text.
Public Sub TipMouse(ByVal hWnd As LongLong, ByVal Box As LongLong, ByVal Text As String, ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim m(0 To 5) As LongLong, p(0 To 1) As LongLong, f As Form
    If Text = "" And mText = "" Then Exit Sub
    If [@Handled]("@CARRY", "") Then
        If Bares > 0 Then
            Set f = BareFormOf(VisualAt(Box))
            If Not f Is Nothing Then
                p(0) = hWnd: p(1) = L
                f.Bare BareTip, hWnd, VarPtr(p(0))
                hWnd = p(0): L = p(1)
            End If
        End If
    End If
    If hWnd <> mWnd Or Box <> mBox Or Text <> mText Then
        If mText <> "" Then Tell 1075                                 ' TTM_DELTOOLW
        mWnd = hWnd: mBox = Box: mText = Text
        If Text = "" Then Exit Sub
        If mTip <> 0 Then If Win32.IsWindow(mTip) = 0 Then mTip = 0          ' (WM_CLOSE, sent to every window of the program)
        If mTip = 0 Then
            ' WS_EX_TOPMOST; WS_POPUP, TTS_ALWAYSTIP, TTS_NOPREFIX
            mTip = Win32.CreateWindowExW(8, StrPtr(Win32.TipClass()), 0, &H80000003, 0, 0, 0, 0, MainWindow, 0, SysInstance(), 0)
            Win32.SendMessageW mTip, 1048, 0, 32767                   ' TTM_SETMAXTIPWIDTH: a line ends only where the text says so
        End If
        Tell 1074                                                     ' TTM_ADDTOOLW
    End If
    m(0) = hWnd: m(1) = Msg: m(2) = W: m(3) = L                       ' MSG
    MemLong(VarPtr(m(4))) = Win32.GetMessageTime()
    Win32.SendMessageW mTip, 1031, 0, VarPtr(m(0))                    ' TTM_RELAYEVENT
End Sub

Private Sub Tell(ByVal Msg As Long)
    Dim t(0 To 6) As LongLong                                         ' TOOLINFOW up to lpszText
    MemLong(VarPtr(t(0))) = 56
    t(1) = mWnd: t(2) = 1
    t(4) = &H7FFF00007FFF^                                            ' the rectangle: all of the window
    t(6) = StrPtr(mText)
    Win32.SendMessageW mTip, Msg, 0, VarPtr(t(0))
End Sub
