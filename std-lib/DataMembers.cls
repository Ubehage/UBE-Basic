VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataMembers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' The names of what a data source can give (vb6-lang/23-components.md "DataSource and data-bound classes, DataMembers, GetDataMember").
Option Explicit

Private mNames As Collection

Private Sub Class_Initialize()
    Set mNames = New Collection
End Sub

Private Function Place(ByVal Index As Variant) As Long
    Dim i As Long
    If VarType(Index) = vbString Then
        For i = 1 To mNames.Count
            If StrComp(mNames(i), Index, vbTextCompare) = 0 Then Place = i: Exit Function
        Next
    Else
        Place = Index
    End If
    If Place < 1 Or Place > mNames.Count Then RaiseNumber 9
End Function

Public Property Get Item(ByVal Index As Variant) As String
Attribute Item.VB_UserMemId = 0
    Item = mNames(Place(Index))
End Property

Public Property Get Count() As Long
    Count = mNames.Count
End Property

Public Sub Add(ByVal DataMember As String)
    mNames.Add DataMember
End Sub

Public Sub Remove(ByVal Index As Variant)
    mNames.Remove Place(Index)
End Sub

Public Sub Clear()
    Set mNames = New Collection
End Sub

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(mNames)
End Function
