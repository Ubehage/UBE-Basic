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

Friend Sub Build()
    MakeButton 5& Or IIf(mSide = 1, 32, 0) Or IIf(OwnAppearance = 0, &H8000&, 0)            ' BS_3STATE, BS_LEFTTEXT, BS_FLAT
    ShowValue
End Sub

Friend Property Get IsSet() As Boolean
    IsSet = (mValue = 1)
End Property

Private Sub ShowValue()
    If Handle = 0 Then Exit Sub
    If Style = 1 Then Again Else Win32.SendMessageW Handle, 241, mValue, 0                 ' BM_SETCHECK
End Sub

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
