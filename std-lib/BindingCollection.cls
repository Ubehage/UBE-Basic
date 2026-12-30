VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "BindingCollection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Objects whose properties show the fields of a record (vb6-lang/23-components.md "BindingCollection"): the class of VB6's component MSBIND.DLL, which
' has no 64-bit version. Error tells of a value that a property refuses when the record moves (VB6 says nothing then). What a property changes to is written when the record is left, whatever UpdateMode is, as VB6 does it.
Option Explicit

Public Event Error(ByVal Error As Long, ByVal Description As String, ByVal Binding As Binding, fCancelDisplay As Boolean)

Private mList As Collection
Private mSource As Object
Private mMember As String
Private mFeed As Feed             ' the records, also while there is no Binding
Private mMode As UpdateMode

Private Sub Class_Initialize()
    Set mList = New Collection
    mMode = vbUpdateWhenPropertyChanges
End Sub

Private Sub Class_Terminate()
    Clear
End Sub

Friend Sub Refused(ByVal Number As Long, ByVal What As String, ByVal Which As Binding)
    Dim quiet As Boolean
    RaiseEvent Error(Number, What, Which, quiet)
End Sub

Public Property Get DataSource() As Object
    Set DataSource = mSource
End Property

' Error 13: that is no source. Nothing: the objects keep what they show.
Public Property Set DataSource(ByVal NewSource As Object)
    Dim f As Feed, b As Binding
    If Not NewSource Is Nothing Then
        Set f = Feeds.FeedOf(NewSource, mMember)
        If f Is Nothing Then RaiseNumber 13
    End If
    Set mSource = NewSource
    Set mFeed = f
    For Each b In mList
        b.TakeFrom mSource, mMember
    Next
End Property

Public Property Get DataMember() As String
    DataMember = mMember
End Property

Public Property Let DataMember(ByVal NewMember As String)
    If NewMember = mMember Then Exit Property
    mMember = NewMember
    If Not mSource Is Nothing Then Set DataSource = mSource
End Property

Public Property Get UpdateMode() As UpdateMode
    UpdateMode = mMode
End Property

Public Property Let UpdateMode(ByVal NewMode As UpdateMode)
    If NewMode < 0 Or NewMode > 2 Then RaiseNumber 5
    mMode = NewMode
End Property

' The property shows the field at once. When it cannot, there is an error and no Binding.
Public Function Add(ByVal Object As Object, Optional ByVal PropertyName As String, Optional ByVal DataField As String, _
    Optional ByVal DataFormat As StdDataFormat, Optional ByVal Key As String) As Binding
    Dim b As Binding
    Set b = New Binding
    b.Begin ObjPtr(Me), Object, PropertyName, Key
    If Not DataFormat Is Nothing Then Set b.DataFormat = DataFormat
    b.TakeFrom mSource, mMember
    b.DataField = DataField
    mList.Add b
    Set Add = b
End Function

' 0: there is none. Of those with the same key it is the first.
Private Function PlaceOf(ByVal Index As Variant) As Long
    Dim i As Long, b As Binding
    If VarType(Index) = vbString Then
        For Each b In mList
            i = i + 1
            If StrComp(b.Key, Index, vbTextCompare) = 0 Then PlaceOf = i: Exit Function
        Next
    Else
        PlaceOf = Index
        If PlaceOf < 1 Or PlaceOf > mList.Count Then RaiseNumber 5
    End If
End Function

' (No such key: Nothing.)
Public Property Get Item(ByVal Index As Variant) As Binding
Attribute Item.VB_UserMemId = 0
    Dim i As Long
    i = PlaceOf(Index)
    If i > 0 Then Set Item = mList(i)
End Property

Public Property Get Count() As Long
    Count = mList.Count
End Property

' (What waits to be written is not.)
Public Sub Remove(ByVal Index As Variant)
    Dim i As Long, b As Binding
    i = PlaceOf(Index)
    If i = 0 Then RaiseNumber 5
    Set b = mList(i)
    mList.Remove i
    b.Leave
End Sub

Public Sub Clear()
    Dim b As Binding
    For Each b In mList
        b.Leave
    Next
    Set mList = New Collection
End Sub

' The objects show the record again.
Public Sub UpdateControls()
    Dim b As Binding
    For Each b In mList
        b.ShowAgain
    Next
End Sub

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(mList)
End Function
