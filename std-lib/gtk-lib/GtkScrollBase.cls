VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkScrollBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What GtkHScrollBar and GtkVScrollBar share. GTK's bar counts from 0; Max may lie below Min. It has no arrows, and takes no keys by itself.
Option Explicit
Inherits GtkControl
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru
Hides Click DblClick MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave

Public Event Change()
Public Event Scroll()

Private mMin As Long
Private mMax As Long
Private mValue As Long
Private mSmall As Long
Private mLarge As Long
Private mBar As LongLong          ' GtkAdjustment
Private mFrom As Long             ' the value that the last Change told of
Private mDown As Boolean          ' the mouse button is down on it
Private mQuiet As Boolean

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mMin = 0: mMax = 32767: mValue = 0: mSmall = 1: mLarge = 1: mFrom = 0: mDown = False
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkScrollBase
    CopyControl Other
    Set o = Other
    mMin = o.Min: mMax = o.Max: mValue = o.Value: mSmall = o.SmallChange: mLarge = o.LargeChange
    mFrom = mValue
End Sub

Friend Property Get IsUpright() As Boolean
End Property

Friend Sub Build()
    Dim w As LongLong
    mValue = Within(mValue)
    mFrom = mValue
    mBar = gtk_adjustment_new(0, 0, 1, 1, 1, 1)
    w = gtk_scrollbar_new(-CLng(IsUpright), mBar)
    gtk_widget_set_focusable w, 1
    PutWidget w, True
    ShowAll
    Listen mBar, "value-changed", ObjPtr(Me), sgScrolled
End Sub

Friend Sub Ended()
    mBar = 0
End Sub

Private Sub ShowAll()
    Dim n As Double
    If mBar = 0 Then Exit Sub
    n = Abs(CDbl(mMax) - mMin)
    mQuiet = True
    gtk_adjustment_configure mBar, Abs(CDbl(mValue) - mMin), 0, n + mLarge, mSmall, mLarge, mLarge
    mQuiet = False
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

Private Sub Take(ByVal V As LongLong)
    V = Within(V)
    If V = mValue Then Exit Sub
    mValue = V: mFrom = V
    ShowAll
    RaiseEvent Change
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Dim v As Long, d As LongLong
    d = IIf(mMax < mMin, -1, 1)
    Select Case What
    Case sgScrolled
        If mQuiet Then Exit Function
        v = Within(mMin + d * CLngLng(gtk_adjustment_get_value(mBar)))
        If v = mValue Then Exit Function
        mValue = v
        If mDown Then RaiseEvent Scroll Else mFrom = v: RaiseEvent Change
    Case sgPress
        mDown = True: mFrom = mValue
    Case sgRelease
        mDown = False
        If mValue <> mFrom Then mFrom = mValue: RaiseEvent Change
    Case sgMove
    Case sgKeyDown
        Signal = ControlSignal(What, A, B, C, X, Y)
        If Signal <> 0 Or Widget = 0 Or ShiftIn(C) <> 0 Then Exit Function
        Signal = 1
        Select Case KeyCodeOf(A, B)
        Case 37, 38: Take mValue - d * mSmall
        Case 39, 40: Take mValue + d * mSmall
        Case 33: Take mValue - d * mLarge
        Case 34: Take mValue + d * mLarge
        Case 36: Take mMin
        Case 35: Take mMax
        Case Else: Signal = 0
        End Select
    Case Else
        Signal = ControlSignal(What, A, B, C, X, Y)
    End Select
End Function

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
    If Not IsRaw Then ShowAll: Take mValue
End Property

Public Property Get Max() As Long
    Ready
    Max = mMax
End Property

Public Property Let Max(ByVal NewMax As Long)
    Ready
    mMax = NewMax
    If Not IsRaw Then ShowAll: Take mValue
End Property

Public Property Get SmallChange() As Long
    Ready
    SmallChange = mSmall
End Property

Public Property Let SmallChange(ByVal NewChange As Long)
    Ready
    If NewChange < 1 Then RaiseNumber 380
    mSmall = NewChange
    ShowAll
End Property

Public Property Get LargeChange() As Long
    Ready
    LargeChange = mLarge
End Property

Public Property Let LargeChange(ByVal NewChange As Long)
    Ready
    If NewChange < 1 Then RaiseNumber 380
    mLarge = NewChange
    ShowAll
End Property
