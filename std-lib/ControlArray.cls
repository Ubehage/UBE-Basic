VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ControlArray"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Index", "450"
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "All"
Attribute VB_Ext_KEY = "Homes", "Loads"
' A control array (vb6-lang/20-forms.md "Control arrays"): the controls of one name on a form, each with an Index. The form has one
' of these per array, for as long as the form object lives. An element that is unloaded stays here: a program that kept it has the
' same object again after the next Load.
Option Explicit

Private mForm As LongLong         ' the form's address; 0 when that is gone
Private mName As String
Private mTable As LongLong        ' the form's handlers for the events of its elements (compiler/ClassGen.cls), and where a control
Private mOffset As LongLong       ' keeps its list of connections
Private mAt() As Long             ' the indices, rising, and the element of each
Private mBox() As Control
Private mCount As Long

' ---------------------------------------------------------------- for std-lib

Friend Sub Start(ByVal Form As LongLong, ByVal ArrayName As String, ByVal Table As LongLong, ByVal Offset As LongLong)
    mForm = Form
    If ProjectCarried Then CarryOn ObjPtr(Me), Form, MemLongLong(Form + OBJ_HOME)
    mName = ArrayName
    mTable = Table
    mOffset = Offset
    ReDim mAt(0 To 7): ReDim mBox(0 To 7)
End Sub

Friend Property Get FormAddress() As LongLong
    FormAddress = mForm
End Property

Friend Sub Orphan()
    mForm = 0
End Sub

Friend Property Get OwnName() As String
    OwnName = mName
End Property

Private Sub Ready()
    If mForm = 0 Then FormError 364
    FormObject(mForm).Ready
End Sub

' Where Index is in mAt, or where it would go.
Private Function PlaceOf(ByVal Index As Long) As Long
    Dim lo As Long, hi As Long, md As Long
    hi = mCount
    Do While lo < hi
        md = (lo + hi) \ 2
        If mAt(md) < Index Then lo = md + 1 Else hi = md
    Loop
    PlaceOf = lo
End Function

' The element Index, loaded or not, or Nothing.
Private Function Known(ByVal Index As Long) As Control
    Dim p As Long
    p = PlaceOf(Index)
    If p < mCount Then If mAt(p) = Index Then Set Known = mBox(p)
End Function

' The element Index on Box, all its properties as in a new control: the form sets them, or Load copies them.
Friend Sub Attach(ByVal Index As Long, ByVal Box As Visual, ByVal ByCode As Boolean)
    Dim c As Control, p As Long, i As Long
    Set c = Known(Index)
    If c Is Nothing Then
        If mCount > UBound(mAt) Then ReDim Preserve mAt(0 To mCount * 2): ReDim Preserve mBox(0 To mCount * 2)
        Set c = FormObject(mForm).[@new](mName)
        p = PlaceOf(Index)
        For i = mCount To p + 1 Step -1
            mAt(i) = mAt(i - 1)
            Set mBox(i) = mBox(i - 1)
        Next
        mAt(p) = Index
        Set mBox(p) = c
        mCount = mCount + 1
        ' (it is the source of its events and their owner at once: ElementForm finds the form)
        EvAttach ObjPtr(c), ObjPtr(c), mTable, mOffset
    End If
    c.ElementIndex = Index
    c.ByCode = ByCode
    c.Attach Box, mName
End Sub

' The loaded element with the lowest index, or the highest one.
Private Function EndOne(ByVal Highest As Boolean) As Control
    Dim i As Long
    For i = 0 To mCount - 1
        If Not mBox(i).IsGone Then
            Set EndOne = mBox(i)
            If Not Highest Then Exit Function
        End If
    Next
End Function

' ---------------------------------------------------------------- the members

' The Load statement: a new element like the first one, not visible.
Public Sub [@Load](ByVal Index As Integer)
    Dim c As Control, first As Control
    Ready
    If Index < 0 Then FormError 341
    Set c = Known(Index)
    If Not c Is Nothing Then If Not c.IsGone Then FormError 360
    Set first = EndOne(False)
    Attach Index, VisualAt(first.BoxAddress), True
    Set c = Known(Index)
    c.CopyFrom first
    c.Built
End Sub

Public Property Get Item(ByVal Index As Integer) As Control
Attribute Item.VB_UserMemId = 0
    Dim c As Control
    Ready
    If Index < 0 Then FormError 341
    Set c = Known(Index)
    If Not c Is Nothing Then If c.IsGone Then Set c = Nothing
    If c Is Nothing Then FormError 340, Index
    Set Item = c
End Property

Public Property Get Count() As Long
    Dim i As Long, n As Long
    Ready
    For i = 0 To mCount - 1
        If Not mBox(i).IsGone Then n = n + 1
    Next
    Count = n
End Property

Public Property Get LBound() As Long
    Ready
    LBound = EndOne(False).ElementIndex
End Property

Public Property Get UBound() As Long
    Ready
    UBound = EndOne(True).ElementIndex
End Property

Public Function [_NewEnum]() As IUnknown
Attribute [_NewEnum].VB_UserMemId = -4
    Dim all As Collection, i As Long
    Ready
    Set all = New Collection
    For i = 0 To mCount - 1
        If Not mBox(i).IsGone Then all.Add mBox(i)
    Next
    Set [_NewEnum] = EachStart(all)
End Function
