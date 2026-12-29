VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Shelf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mList As Collection

Private Sub Class_Initialize()
    Set mList = New Collection
End Sub

Public Sub Add(ByVal Thing As Variant, Optional ByVal Key As Variant)
    If IsMissing(Key) Then mList.Add Thing Else mList.Add Thing, Key
End Sub

Public Property Get Count() As Long
    Count = mList.Count
End Property

Public Property Get Item(ByVal Index As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    If IsObject(mList(Index)) Then Set Item = mList(Index) Else Item = mList(Index)
End Property

Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mList.[_NewEnum]
End Function

Public Function Pick(ByVal Index As Long) As Gauge
    Set Pick = mList(Index)
End Function
