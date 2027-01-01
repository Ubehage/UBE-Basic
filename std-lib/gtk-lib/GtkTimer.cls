VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkTimer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Timer, from GLib's loop: it counts from the end of its event.
Option Explicit
Inherits GtkControl
Hides DragMode DragIcon Drag DragOver DragDrop
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru RightToLeft
Hides Container Left Top Width Height Move Visible TabIndex TabStop CausesValidation SetFocus ZOrder Refresh MousePointer MouseIcon
Hides HelpContextID WhatsThisHelpID ToolTipText Click DblClick GotFocus LostFocus KeyDown KeyPress KeyUp MouseDown MouseMove MouseUp MouseWheel MouseTilt
Hides MouseEnter MouseLeave Validate

Public Event Timer()

Private mWait As Long             ' Interval
Private mId As Long               ' of GLib's timer that runs, 0 when none does,
Private mBlock As LongLong        ' and what it is told with
Private mBusy As Boolean

Private Sub Class_Terminate()
    Halt
End Sub

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    Halt
    mWait = 0: mBusy = False
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkTimer
    CopyControl Other
    Set o = Other
    mWait = o.Interval
End Sub

Friend Property Get TakesTab() As Boolean
End Property

Friend Sub Build()
    Widget = 1                                                  ' (it is there; it has nothing to be seen)
    Begin
End Sub

Friend Sub ShowShared()
End Sub

Friend Sub Ended()
    Halt
End Sub

Private Sub Begin()
    If mId <> 0 Or mBusy Or mWait = 0 Or Not IsOn Or Widget = 0 Then Exit Sub
    mId = TimeStart(ObjPtr(Me), mWait, mBlock)
End Sub

Private Sub Halt()
    If mId <> 0 Then TimeEnds mId, mBlock
    mId = 0
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    ' (GLib's timer ends by itself with this answer; what it was told with is in use until then)
    mId = 0
    SysFree mBlock
    mBusy = True
    RaiseEvent Timer
    mBusy = False
    Begin
End Function

Friend Sub EnabledChanged()
    If IsRaw Then Exit Sub
    If IsOn Then Begin Else Halt
End Sub

Friend Sub PutPointer()
End Sub

Public Property Get Interval() As Long
    Ready
    Interval = mWait
End Property

Public Property Let Interval(ByVal NewInterval As Long)
    Ready
    If NewInterval < 0 Then RaiseNumber 380
    If NewInterval = mWait Then Exit Property
    mWait = NewInterval
    If IsRaw Then Exit Property
    Halt
    Begin
End Property
