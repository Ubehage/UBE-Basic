VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataBindings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' The bindable properties of a UserControl or an ActiveX control (vb6-lang/23-components.md "DataBindings, DataBinding"), by number from 1 or by name.
Option Explicit

Private mList As Collection

Friend Sub Start(ByVal Owner As LongLong, ByVal Names As String)
    Dim n As Variant, b As DataBinding
    Set mList = New Collection
    For Each n In Split(Names, "|")
        If n <> "" Then
            Set b = New DataBinding
            b.Start Owner, n
            mList.Add b
        End If
    Next
End Sub

Friend Sub Leave()
    Dim b As DataBinding
    For Each b In mList
        b.Leave
    Next
End Sub

Friend Sub CopyOf(ByVal Other As DataBindings)
    Dim b As DataBinding
    For Each b In mList
        b.CopyOf Other.Named(b.PropertyName)
    Next
End Sub

Friend Function Named(ByVal Name As String) As DataBinding
    Dim b As DataBinding
    For Each b In mList
        If StrComp(b.PropertyName, Name, vbTextCompare) = 0 Then Set Named = b: Exit Function
    Next
End Function

Friend Sub Join(ByVal On1 As Form)
    Dim b As DataBinding
    For Each b In mList
        b.Join On1
    Next
End Sub

' What the .frm says of them.
Friend Sub FromFile(ByVal Said As Collection)
    Dim b As DataBinding, s As DataBinding
    For Each s In Said
        Set b = Named(s.PropertyName)
        If Not b Is Nothing Then b.CopyOf s
    Next
End Sub

Public Property Get Item(ByVal Index As Variant) As DataBinding
Attribute Item.VB_UserMemId = 0
    Dim i As Long
    If VarType(Index) = vbString Then
        Set Item = Named(Index)
        If Item Is Nothing Then RaiseNumber 5
    Else
        i = Index
        If i < 1 Or i > mList.Count Then RaiseNumber 9
        Set Item = mList(i)
    End If
End Property

Public Property Get Count() As Long
    Count = mList.Count
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Set [_NewEnum] = EachStart(mList)
End Function
