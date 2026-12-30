VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OptionButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's OptionButton (vb6-lang/21-controls-a.md "OptionButton"): at most one of those on the same form, Frame or PictureBox is on.
Option Explicit
Inherits Button

Private mValue As Boolean
Private mSide As Long             ' Alignment: 1 is the button on the right
Private mComes As Boolean         ' it got the focus, not from the mouse: that selects it, after GotFocus

Friend Sub Reset()
    ResetButton
    mValue = False: mSide = 0: mComes = False
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As OptionButton
    CopyButton Other
    Set o = Other
    mSide = o.Alignment
    If o.Value Then TurnOn
End Sub

Friend Property Get SideKind() As Long
    If OwnStyle = 0 Then SideKind = &H200
End Property

Friend Sub Build()
    MakeButton 4& Or IIf(mSide = 1, 32, 0) Or IIf(OwnAppearance = 0, &H8000&, 0)            ' BS_RADIOBUTTON, BS_LEFTTEXT, BS_FLAT
    ShowValue
End Sub

Friend Function DrawInstead(ByVal Dc As LongLong, ByVal State As Long) As Boolean
    DrawInstead = DrawMarked(Dc, State, 2, -CLng(mValue), mSide)
End Function

Friend Property Get IsSet() As Boolean
    IsSet = mValue
End Property

' Tab goes to the one that is on.
Friend Property Get StopsTab() As Boolean
    StopsTab = mValue And TabStop
End Property

Friend Function SameGroup(ByVal Other As Control) As Boolean
    If TypeOf Other Is OptionButton Then SameGroup = (Other.BoxAddress = BoxAddress)
End Function

Private Sub ShowValue()
    If Handle = 0 Then Exit Sub
    If Style = 1 Then Again Else Win32.SendMessageW Handle, 241, -CLng(mValue), 0          ' BM_SETCHECK
End Sub

Friend Sub TurnOff()
    If Not mValue Then Exit Sub
    mValue = False
    ShowValue
End Sub

' On, and the others of its group off: only this one will have a Click.
Private Sub TurnOn()
    Dim c As Control, o As OptionButton
    For Each c In FormObject(FormAddress).Items
        If Not c Is Me Then
            If SameGroup(c) Then Set o = c: o.TurnOff
        End If
    Next
    mValue = True
    ShowValue
End Sub

Friend Sub Press()
    If mValue Then Exit Sub
    TurnOn
    RaiseClick
End Sub

Friend Sub AccessPressed(ByVal Alone As Boolean)
    Win32.SetFocus Handle
End Sub

Friend Sub FocusSettled()
    Dim comes As Boolean
    comes = mComes
    mComes = False
    If comes And Handle <> 0 And IsOn Then Press
End Sub

Friend Sub Notify(ByVal Code As Long)
    If Code = 0 And Not mComes Then Press          ' (Windows' own click for the focus is not used)
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    If Msg = 7 Then mComes = Not IsHeld            ' WM_SETFOCUS
    If Msg = 515 Then
        ' MouseDown, DblClick, MouseUp
        OnMessage = True
        If NativeMessage(513, W, L, Result) Then Exit Function
        If Handle <> 0 Then RaiseDblClick
    Else
        OnMessage = ButtonMessage(Msg, W, L, Result)
    End If
End Function

Friend Sub AppearanceChanged()
    FlatChanged
End Sub

Public Property Get Value() As Boolean
Attribute Value.VB_UserMemId = 0
    Ready
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Boolean)
    Ready
    If NewValue = mValue Then Exit Property
    If IsRaw Then
        If NewValue Then TurnOn Else mValue = False        ' (of several in the .frm the last one stays on; no Click)
    ElseIf NewValue Then
        Press
    Else
        TurnOff
    End If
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
