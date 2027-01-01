VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ObjectList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Index", "450"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
Attribute VB_Ext_KEY = "Homes", "-"
' What Forms gives a program: items by number from 0.
Option Explicit

Private mItems As Collection

Friend Sub Start(ByVal Items As Collection)
    Set mItems = Items
End Sub

Public Property Get Item(ByVal Index As Variant) As Object
Attribute Item.VB_UserMemId = 0
    Dim i As Long
    i = Index
    If i < 0 Or i >= mItems.Count Then RaiseNumber 9
    Set Item = mItems(i + 1)
End Property

Public Property Get Count() As Long
Attribute Count.VB_Ext_KEY = "Let", "380"
    Count = mItems.Count
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(mItems)
End Function
