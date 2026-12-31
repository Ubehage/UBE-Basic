VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ParentControls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
' What is on the form that a UserControl is on: the form itself, then all its controls (vb6-lang/23-components.md "ParentControls"), by number from 0.
Option Explicit

Private mOf As UserControl
Private mKind As Long

Friend Sub Start(ByVal Of As UserControl)
    Set mOf = Of
    mKind = 1
End Sub

' vbExtender: a UserControl as its form sees it; vbNoExtender: the UserControl itself.
Public Property Get ParentControlsType() As Long
    ParentControlsType = mKind
End Property

Public Property Let ParentControlsType(ByVal NewType As Long)
    If NewType < 0 Or NewType > 1 Then RaiseNumber 380
    mKind = NewType
End Property

Private Function All() As Collection
    Dim c As Control, f As Form, e As VBControlExtender
    Set All = New Collection
    Set f = FormObject(mOf.Around.FormAddress)
    All.Add f
    For Each c In f.Items
        If mKind = 0 And TypeOf c Is VBControlExtender Then
            Set e = c
            All.Add e.Object
        Else
            All.Add c
        End If
    Next
End Function

Public Property Get Item(ByVal Index As Long) As Object
Attribute Item.VB_UserMemId = 0
    Dim list As Collection
    Set list = All()
    If Index < 0 Or Index >= list.Count Then RaiseNumber 9
    Set Item = list(Index + 1)
End Property

Public Property Get Count() As Long
    Count = All().Count
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(All())
End Function
