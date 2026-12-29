VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CommandButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's CommandButton (vb6-lang/21-controls-a.md "CommandButton").
Option Explicit
Inherits Button
Hides ForeColor DblClick Validate

Private mPressed As Boolean       ' Value: only while Click runs
Private mDefault As Boolean
Private mCancel As Boolean

Friend Sub Reset()
    ResetButton
    mDefault = False: mCancel = False: mPressed = False
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    CopyButton Other
End Sub

Friend Sub Build()
    MakeButton 0
End Sub

Friend Property Get TakesEnter() As Boolean
    TakesEnter = True
End Property

Friend Sub Press()
    mPressed = True
    RaiseClick
    mPressed = False
End Sub

Friend Property Get IsDefault() As Boolean
    IsDefault = mDefault
End Property

Friend Property Get IsCancel() As Boolean
    IsCancel = mCancel
End Property

Friend Sub NoDefault()
    mDefault = False
End Sub

Friend Sub NoCancel()
    mCancel = False
End Sub

Public Property Get Value() As Boolean
Attribute Value.VB_UserMemId = 0
    Ready
    Value = mPressed
End Property

Public Property Let Value(ByVal NewValue As Boolean)
    Ready
    If NewValue Then Press
End Property

Public Property Get Default() As Boolean
    Ready
    Default = mDefault
End Property

Public Property Let Default(ByVal NewDefault As Boolean)
    Dim old As Control
    Ready
    If NewDefault = mDefault Then Exit Property
    If NewDefault Then
        Set old = FormOf().DefaultButton
        If Not old Is Nothing Then old.NoDefault
    End If
    mDefault = NewDefault
    If Not FormOf().IsMaking Then FormOf().ShowDefaults
End Property

Public Property Get Cancel() As Boolean
    Ready
    Cancel = mCancel
End Property

Public Property Let Cancel(ByVal NewCancel As Boolean)
    Dim old As Control
    Ready
    If NewCancel = mCancel Then Exit Property
    If NewCancel Then
        Set old = FormOf().CancelButton
        If Not old Is Nothing Then old.NoCancel
    End If
    mCancel = NewCancel
End Property
