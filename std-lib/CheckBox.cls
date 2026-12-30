VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CheckBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's CheckBox (vb6-lang/21-controls-a.md "CheckBox").
Option Explicit
Inherits Button
Hides DblClick
Shows DataSource DataField DataMember DataChanged DataFormat

Private mValue As Long            ' vbUnchecked, vbChecked, vbGrayed
Private mSide As Long             ' Alignment: 1 is the box on the right

Friend Sub Reset()
    ResetButton
    mValue = 0: mSide = 0
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As CheckBox
    CopyButton Other
    Set o = Other
    mValue = o.Value: mSide = o.Alignment
End Sub

Friend Property Get BoundValue() As Variant
    If mValue = 2 Then BoundValue = Null Else BoundValue = CInt(mValue)
End Property

' (Null: it is gray.)
Friend Property Let BoundValue(ByVal NewValue As Variant)
    If IsNull(NewValue) Then
        Value = 2
    ElseIf VarType(NewValue) = vbInteger Or VarType(NewValue) = vbLong Or VarType(NewValue) = vbByte Then
        If NewValue >= 0 And NewValue <= 2 Then Value = NewValue Else Value = 1
    Else
        Value = -CLng(CBool(NewValue))
    End If
End Property

Friend Property Get ClickAlters() As Boolean
    ClickAlters = True
End Property

Friend Property Get SideKind() As Long
    If OwnStyle = 0 Then SideKind = &H200
End Property

Friend Sub Build()
    MakeButton 5& Or IIf(mSide = 1, 32, 0) Or IIf(OwnAppearance = 0, &H8000&, 0)            ' BS_3STATE, BS_LEFTTEXT, BS_FLAT
    ShowValue
End Sub

Friend Function DrawInstead(ByVal Dc As LongLong, ByVal State As Long) As Boolean
    DrawInstead = DrawMarked(Dc, State, 3, mValue, mSide)
End Function

Friend Property Get IsSet() As Boolean
    IsSet = (mValue = 1)
End Property

Private Sub ShowValue()
    If Handle = 0 Then Exit Sub
    If Style = 1 Then Again Else Win32.SendMessageW Handle, 241, mValue, 0                 ' BM_SETCHECK
End Sub

#If Win32 Then
' Windows' button leaves the box of a flat grayed one out (in VB6 too): it is drawn here, each time after Windows has drawn the rest.
Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim dc As LongLong
    OnMessage = ButtonMessage(Msg, W, L, Result)
    If Handle = 0 Or mValue <> 2 Or OwnAppearance <> 0 Or OwnStyle = 1 Then Exit Function         ' (nothing here may load the form again: it can be ending)
    If StylesOn(Handle) Then Exit Function
    Select Case Msg
    Case 7, 8, 10, 12, 15, 241, 243, 513, 514, 533, 792       ' WM_SETFOCUS, KILLFOCUS, ENABLE, SETTEXT, PAINT, BM_SETCHECK, SETSTATE, the button, PRINTCLIENT
        If Not OnMessage Then Result = Win32.CallWindowProcW(NativeProc, Handle, Msg, W, L): OnMessage = True
        If Handle = 0 Then Exit Function
        If Msg = 792 Then DrawGrayed W: Exit Function
        dc = Win32.GetDC(Handle)
        DrawGrayed dc
        Win32.ReleaseDC Handle, dc
    End Select
End Function

Private Sub DrawGrayed(ByVal Dc As LongLong)
    Dim r(0 To 3) As Long, side As Long
    Win32.GetClientRect Handle, VarPtr(r(0))
    side = 13 * ScreenDpi() \ 96
    If mSide = 1 Then r(0) = r(2) - side
    r(1) = (r(3) - side) \ 2
    r(2) = r(0) + side: r(3) = r(1) + side
    Win32.DrawFrameControl Dc, VarPtr(r(0)), 4, &H4500        ' DFC_BUTTON: DFCS_BUTTONCHECK, DFCS_CHECKED, DFCS_INACTIVE, DFCS_FLAT
End Sub
#End If

' The user's click: a grayed one is off afterwards.
Friend Sub Press()
    If mValue = 0 Then mValue = 1 Else mValue = 0
    ShowValue
    RaiseClick
End Sub

Friend Sub AppearanceChanged()
    FlatChanged
End Sub

Public Property Get Value() As Integer
Attribute Value.VB_UserMemId = 0
    Ready
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Integer)
    Ready
    If NewValue < 0 Or NewValue > 2 Then RaiseNumber 380
    If NewValue = mValue Then Exit Property
    mValue = NewValue
    ShowValue
    If Not IsRaw Then RaiseClick
End Property

Public Property Get Alignment() As Integer
    Ready
    Alignment = mSide
End Property

Public Property Let Alignment(ByVal NewAlignment As Integer)
    Ready
    If NewAlignment < 0 Or NewAlignment > 1 Then RaiseNumber 380
    mSide = NewAlignment
    SideChanged mSide
End Property
