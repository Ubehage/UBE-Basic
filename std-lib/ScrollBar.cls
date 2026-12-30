VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ScrollBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What HScrollBar and VScrollBar share (vb6-lang/22-controls-b.md): Windows' scroll bar counts from 0, Min is there; Max may lie below Min.
Option Explicit
Inherits Control
Hides Appearance BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides Click DblClick MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate

Public Event Change()
Public Event Scroll()

Private mMin As Long
Private mMax As Long
Private mValue As Long
Private mSmall As Long
Private mLarge As Long
Private mUnit As LongLong         ' what one step of Windows' position means: above 1 only when the range has more than 2^31 values
Private mFrom As Long             ' the value the last Change event told of, while the thumb is dragged
Private mDrag As Boolean

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mMin = 0: mMax = 32767: mValue = 0: mSmall = 1: mLarge = 1: mUnit = 1: mDrag = False
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As ScrollBar
    CopyControl Other
    Set o = Other
    mMin = o.Min: mMax = o.Max: mValue = o.Value: mSmall = o.SmallChange: mLarge = o.LargeChange
End Sub

Friend Property Get IsUpright() As Boolean
End Property

Friend Sub Build()
    MakeNative Win32.ScrollClass(), &H10000 Or -CLng(IsUpright), 0, ""                              ' WS_TABSTOP, SBS_VERT
    ShowAll
End Sub

' With RightToLeft Min is at the right end of one that lies.
Private Function IsTurned() As Boolean
    If OwnRight Then IsTurned = Not IsUpright
End Function

Friend Sub SideTurned()
    ShowAll
End Sub

' Range, place and size of the thumb as Windows has them.
Private Sub ShowAll()
    Dim i(0 To 6) As Long, n As LongLong, p As LongLong                                     ' SCROLLINFO
    If Handle = 0 Then Exit Sub
    n = Abs(CLngLng(mMax) - mMin)
    p = mLarge
    mUnit = 1
    Do While (n + p) \ mUnit > 2147483600
        mUnit = mUnit + 1
    Loop
    i(0) = 28: i(1) = 7                                                                     ' SIF_RANGE, SIF_PAGE, SIF_POS
    p = p \ mUnit
    If p < 1 Then p = 1
    ' (a share of nothing, in the units that VB6 has here, gets Windows' standard box and not the smallest one)
    If p * 32767 < n \ mUnit + p Then p = 0
    i(3) = n \ mUnit + p + (p > 0): i(4) = p: i(5) = Abs(CLngLng(mValue) - mMin) \ mUnit
    If IsTurned() Then i(5) = n \ mUnit - i(5)
    Win32.SetScrollInfo Handle, 2, VarPtr(i(0)), 1                                          ' SB_CTL
    If IsOn Then Win32.EnableWindow Handle, 1
End Sub

' A value between Min and Max.
Private Function Within(ByVal V As LongLong) As Long
    Dim lo As Long, hi As Long
    lo = mMin: hi = mMax
    If lo > hi Then lo = mMax: hi = mMin
    If V < lo Then V = lo
    If V > hi Then V = hi
    Within = V
End Function

Private Sub Take(ByVal V As Long)
    If V = mValue Then Exit Sub
    mValue = V
    mFrom = V
    ShowAll
    RaiseEvent Change
End Sub

' The user moved it (WM_HSCROLL, WM_VSCROLL).
Friend Sub Scrolled(ByVal Code As Long)
    Dim i(0 To 6) As Long, d As LongLong, v As Long
    d = 1
    If mMax < mMin Then d = -1
    If IsTurned() And Code < 4 Then Code = Code Xor 1                                       ' (6 and 7, Home and End, stay)
    Select Case Code
    Case 0: Take Within(mValue - d * mSmall)                                                ' SB_LINELEFT and so on
    Case 1: Take Within(mValue + d * mSmall)
    Case 2: Take Within(mValue - d * mLarge)
    Case 3: Take Within(mValue + d * mLarge)
    Case 6: Take mMin
    Case 7: Take mMax
    Case 4, 5
        i(0) = 28: i(1) = 16                                                                ' SIF_TRACKPOS
        Win32.GetScrollInfo Handle, 2, VarPtr(i(0))
        If IsTurned() Then i(6) = Abs(CLngLng(mMax) - mMin) \ mUnit - i(6)
        v = Within(mMin + d * i(6) * mUnit)
        If Not mDrag Then mDrag = True: mFrom = mValue
        If Code = 5 Then
            If v = mValue Then Exit Sub
            mValue = v
            RaiseEvent Scroll
        Else
            mDrag = False
            mValue = v
            ShowAll
            If v <> mFrom Then RaiseEvent Change                                            ' not when it is back where it was
        End If
    End Select
End Sub

' ---------------------------------------------------------------- the members

Public Property Get Value() As Long
Attribute Value.VB_UserMemId = 0
    Ready
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    Ready
    If IsRaw Then mValue = NewValue: Exit Property
    If Within(NewValue) <> NewValue Then RaiseNumber 380
    Take NewValue
End Property

Public Property Get Min() As Long
    Ready
    Min = mMin
End Property

Public Property Let Min(ByVal NewMin As Long)
    Ready
    mMin = NewMin
    RangeChanged
End Property

Public Property Get Max() As Long
    Ready
    Max = mMax
End Property

Public Property Let Max(ByVal NewMax As Long)
    Ready
    mMax = NewMax
    RangeChanged
End Property

' A value outside the new range goes to the nearest end.
Private Sub RangeChanged()
    Dim v As Long
    If IsRaw Then Exit Sub
    v = Within(mValue)
    If v = mValue Then ShowAll Else Take v
End Sub

Public Property Get SmallChange() As Long
    Ready
    SmallChange = mSmall
End Property

Public Property Let SmallChange(ByVal NewStep As Long)
    Ready
    If NewStep < 1 Then RaiseNumber 380
    mSmall = NewStep
End Property

Public Property Get LargeChange() As Long
    Ready
    LargeChange = mLarge
End Property

Public Property Let LargeChange(ByVal NewStep As Long)
    Ready
    If NewStep < 1 Then RaiseNumber 380
    mLarge = NewStep
    ShowAll
End Property
