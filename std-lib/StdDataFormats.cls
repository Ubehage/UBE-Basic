VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StdDataFormats"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' Formats kept together, by number from 0 or by the name given to Add (of VB6's component MSSTDFMT.DLL).
Option Explicit

Private mList As Collection
Private mNames As Collection      ' the names, "" for none, in the same order

Private Sub Class_Initialize()
    Clear
End Sub

' Its number from 1 in mList.
Private Function PlaceOf(ByVal Index As Variant) As Long
    Dim i As Long
    If VarType(Index) = vbString Then
        For i = 1 To mList.Count
            If Index <> "" Then If StrComp(mNames(i), Index, vbTextCompare) = 0 Then PlaceOf = i: Exit Function
        Next
        RaiseNumber 5
    End If
    PlaceOf = CLng(Index) + 1
    If PlaceOf < 1 Or PlaceOf > mList.Count Then RaiseNumber 5
End Function

' Index: a name, or the number that it gets (it goes before the one that has that now).
Public Sub Add(ByVal NewFormat As StdDataFormat, Optional ByVal Index As Variant)
    Dim at As Long
    If NewFormat Is Nothing Then RaiseNumber 13
    If IsMissing(Index) Then
        mList.Add NewFormat: mNames.Add ""
    ElseIf VarType(Index) = vbString Then
        mList.Add NewFormat: mNames.Add CStr(Index)
    Else
        at = CLng(Index)
        If at < 0 Or at > mList.Count Then RaiseNumber 5
        If at = mList.Count Then
            mList.Add NewFormat: mNames.Add ""
        Else
            mList.Add NewFormat, , at + 1: mNames.Add "", , at + 1
        End If
    End If
End Sub

Public Sub Remove(ByVal Index As Variant)
    Dim at As Long
    at = PlaceOf(Index)
    mList.Remove at
    mNames.Remove at
End Sub

Public Sub Clear()
    Set mList = New Collection
    Set mNames = New Collection
End Sub

Public Property Get Item(ByVal Index As Variant) As StdDataFormat
Attribute Item.VB_UserMemId = 0
    Set Item = mList(PlaceOf(Index))
End Property

Public Property Get Count() As Long
    Count = mList.Count
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(mList)
End Function
