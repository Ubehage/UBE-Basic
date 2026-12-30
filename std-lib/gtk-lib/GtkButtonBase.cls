VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkButtonBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What GtkCommandButton, GtkCheckBox and GtkOptionButton share: the caption, which is a label of GTK that breaks its lines.
Option Explicit
Inherits GtkControl

Private mText As String
Private mLabel As LongLong

Friend Sub ResetButton()
    ResetShared vbButtonText, vbButtonFace
    mText = ""
End Sub

Friend Sub CopyButton(ByVal Other As GtkControl)
    Dim o As GtkButtonBase
    CopyControl Other
    Set o = Other
    mText = o.Caption
End Sub

' Button 0: a new one; else the check button that has it.
Friend Function MakeLabel(ByVal XAlign As Single, Optional ByVal Button As LongLong) As LongLong
    If Button = 0 Then
        mLabel = gtk_label_new(0)
    Else
        gtk_check_button_set_label Button, U("x")
        mLabel = gtk_widget_get_last_child(Button)
    End If
    gtk_label_set_wrap mLabel, 1
    gtk_label_set_wrap_mode mLabel, 2
    gtk_label_set_xalign mLabel, XAlign
    If XAlign = 0.5 Then gtk_label_set_justify mLabel, 2
    PutText
    MakeLabel = mLabel
End Function

Private Sub PutText()
    If mLabel <> 0 Then gtk_label_set_text_with_mnemonic mLabel, U(Underlined(mText))
End Sub

Friend Sub Ended()
    LabelGone
End Sub

Friend Sub LabelGone()
    mLabel = 0
End Sub

Public Property Get Caption() As String
    Ready
    Caption = mText
End Property

Public Property Let Caption(ByVal NewCaption As String)
    Ready
    mText = NewCaption
    PutText
End Property
