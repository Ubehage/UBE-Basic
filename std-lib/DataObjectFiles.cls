VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataObjectFiles"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' The names of files in a DataObject (vb6-lang/23-components.md "DataObject"), counted from 1.
Option Explicit

Private mOwner As LongLong        ' the DataObject's address, 0 when that is gone
Private mNames As Collection

Friend Sub Start(ByVal Owner As LongLong)
    mOwner = Owner
    Set mNames = New Collection
End Sub

Friend Sub Orphan()
    mOwner = 0
End Sub

Friend Sub Keep(ByVal FileName As String)
    mNames.Add FileName
End Sub

Friend Sub Forget()
    Set mNames = New Collection
End Sub

Friend Function NamesNow(Names() As String) As Long
    Dim i As Long, v As Variant
    NamesNow = mNames.Count
    If NamesNow = 0 Then Exit Function
    ReDim Names(0 To NamesNow - 1)
    For Each v In mNames
        Names(i) = v: i = i + 1
    Next
End Function

Private Function Holder() As DataObject
    Dim d As DataObject
    If mOwner = 0 Then FormError 425
    MemLongLong(VarPtr(d)) = mOwner       ' borrowed
    Set Holder = d
    MemLongLong(VarPtr(d)) = 0
End Function

Public Property Get Item(ByVal Index As Long) As String
Attribute Item.VB_UserMemId = 0
    Holder.NeedFiles
    If Index < 1 Or Index > mNames.Count Then RaiseNumber 9
    Item = mNames(Index)
End Property

Public Property Get Count() As Long
    Holder.NeedFiles
    Count = mNames.Count
End Property

' At the end, or before the name with the number Index.
Public Sub Add(ByVal Filename As String, Optional ByVal Index As Variant)
    Dim i As Long
    Holder.OfferFiles
    If IsMissing(Index) Then mNames.Add Filename: Exit Sub
    i = Index
    If i < 1 Or i > mNames.Count + 1 Then RaiseNumber 9
    If i > mNames.Count Then mNames.Add Filename Else mNames.Add Filename, , i
End Sub

Public Sub Clear()
    Holder.OfferFiles
    Forget
End Sub

Public Sub Remove(ByVal Index As Variant)
    Dim i As Long
    Holder.OfferFiles
    i = Index
    If i < 1 Or i > mNames.Count Then RaiseNumber 9
    mNames.Remove i
End Sub

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Holder.NeedFiles
    Set [_NewEnum] = mNames.[_NewEnum]()
End Function
