VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SelectedControls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
' The controls that a property page is about (vb6-lang/23-components.md "PropertyPage, SelectedControls"), by number from 0.
Option Explicit

Private mList As Collection

Friend Sub Start(ByVal List As Collection)
    Set mList = List
End Sub

Public Property Get Item(ByVal Index As Long) As Object
Attribute Item.VB_UserMemId = 0
    If Index < 0 Or Index >= mList.Count Then RaiseNumber 381
    Set Item = mList(Index + 1)
End Property

Public Property Get Count() As Long
    Count = mList.Count
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(mList)
End Function
