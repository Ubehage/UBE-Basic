VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "TLeaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Inherits TMid
Private mOwn As String
Private mCaption As String

Private Sub Class_Initialize()
    Add "leaf-init"
    mOwn = "own" & Kind
End Sub

Private Sub Class_Terminate()
    TLog.Note "leaf-term " & mOwn
End Sub

Friend Sub Resized()
    Dim Size As Long
    Size = 5
    Add "leaf-resized" & Me.Size & "/" & Size
End Sub

Public Property Get Caption() As String
    Caption = mCaption
End Property

Public Property Let Caption(ByVal Value As String)
Attribute Caption.VB_UserMemId = 0
    mCaption = Value
End Property
