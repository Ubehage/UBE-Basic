VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Timer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "Left Top"
' VB6's Timer (vb6-lang/22-controls-b.md "Timer"): it counts from the end of its event; another Interval counts from the next tick on.
Option Explicit
Inherits Control
Hides Appearance BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru RightToLeft
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides DragMode DragIcon Drag DragOver DragDrop
Hides Container Left Top Width Height Move Visible TabIndex TabStop CausesValidation SetFocus ZOrder Refresh hWnd MousePointer MouseIcon
Hides HelpContextID WhatsThisHelpID ToolTipText Click DblClick GotFocus LostFocus KeyDown KeyPress KeyUp CompositionBegin CompositionChange CompositionEnd MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate ContextMenu Help WindowMessage ShowWhatsThis Validate

Public Event Timer()

Private mWait As Long             ' Interval
Private mId As Long               ' of Windows' timer that runs, 0 when none does
Private mBusy As Boolean          ' its event runs

Private Sub Class_Terminate()
    Halt
End Sub

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    Halt
    mWait = 0: mBusy = False
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Timer
    CopyControl Other
    Set o = Other
    mWait = o.Interval
End Sub

Friend Property Get MayStandFree() As Boolean
    MayStandFree = True
End Property

Friend Property Get TakesTab() As Boolean
End Property

Friend Sub Build()
    Begin
End Sub

Friend Sub FormGone()
    Halt
    If ByCode Then IsGone = True
End Sub

Friend Sub Vanish()
    Halt
    IsGone = True
End Sub

Private Sub Begin()
    If mId <> 0 Or mBusy Or mWait = 0 Or Not IsOn Then Exit Sub
    mId = StartTimer(Me, mWait)
End Sub

Private Sub Halt()
    If mId <> 0 Then StopTimer mId
    mId = 0
End Sub

Friend Sub Tick()
    Halt
    mBusy = True
    RaiseEvent Timer
    mBusy = False
    If FormOf() Is Nothing Or IsGone Then Exit Sub
    Begin
End Sub

Friend Sub EnabledChanged()
    If IsRaw Then Exit Sub
    If IsOn Then Begin Else Halt
End Sub

Public Property Get [_Default]() As Boolean
Attribute [_Default].VB_UserMemId = 0
    [_Default] = Enabled
End Property

Public Property Let [_Default](ByVal NewValue As Boolean)
    Enabled = NewValue
End Property

Public Property Get Interval() As Long
    Ready
    Interval = mWait
End Property

Public Property Let Interval(ByVal NewInterval As Long)
    Ready
    If NewInterval < 0 Then RaiseNumber 380
    mWait = NewInterval
    If Not IsRaw Then Begin
End Property
