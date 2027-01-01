VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkListBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "IntegralHeight MultiSelect Sorted Style"
' ListBox. With Style 1 each item has a check box, and Selected is whether it is checked.
Option Explicit
Inherits GtkListBase
Shows DataSource DataField DataMember DataChanged DataFormat

Public Event ItemCheck(Item As Long)

Private mStyle As Long
Private mWhole As Boolean         ' IntegralHeight

Friend Property Get BoundValue() As Variant
    BoundValue = ItemText(Current())
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Text = TextOfField(NewValue)
End Property

Friend Property Get ClickAlters() As Boolean
    ClickAlters = True
End Property

Friend Sub Reset()
    ResetList
    mStyle = 0: mWhole = True
End Sub

Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkListBox
    CopyList Other
    Set o = Other
    mStyle = o.Style: mWhole = o.IntegralHeight
End Sub

Friend Sub Build()
    If mStyle = 1 Then OwnKind = 0
    PutWidget MakeView(), True
    FitRows
    TakeFirst
End Sub

Friend Property Get WholeRows() As Boolean
    WholeRows = mWhole
End Property

Friend Property Get FocusWidget() As LongLong
    FocusWidget = View
End Property

Friend Function BackParts() As String
    BackParts = IIf(OwnColumns > 0, " gridview", " listview")
End Function

Friend Property Get HasChecks() As Boolean
    HasChecks = mStyle = 1
End Property

Friend Sub RaiseCheck(ByVal At As Long)
    RaiseEvent ItemCheck(At)
End Sub

Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
    Ready
    Text = ItemText(Current())
End Property

' The item with that text becomes the current one; without one, none.
Public Property Let Text(ByVal NewText As String)
    Ready
    ListIndex = FindItem(NewText)
End Property

Public Property Get Selected(ByVal Index As Long) As Boolean
    Ready
    If Index < 0 Or Index >= CountNow Then RaiseNumber 381
    If mStyle = 1 Then Selected = IsChecked(Index) Else Selected = IsChosen(Index)
End Property

Public Property Let Selected(ByVal Index As Long, ByVal NewSelected As Boolean)
    Ready
    If Selected(Index) = NewSelected Then Exit Property
    If mStyle = 1 Then TurnCheck Index Else ChooseOne Index, NewSelected
    If Widget <> 0 Then RaiseClick
End Property

Public Property Get SelCount() As Long
    Dim i As Long
    Ready
    For i = 0 To CountNow - 1
        If Selected(i) Then SelCount = SelCount + 1
    Next
End Property

Public Property Get MultiSelect() As Integer
    Ready
    MultiSelect = OwnKind
End Property

Friend Property Let MultiSelect(ByVal NewKind As Integer)
    OwnKind = NewKind
End Property

Public Property Get IntegralHeight() As Boolean
    Ready
    IntegralHeight = mWhole
End Property

Friend Property Let IntegralHeight(ByVal NewWhole As Boolean)
    mWhole = NewWhole
End Property

' 0: one column, that scrolls down; else so many beside each other, that scroll sideways. A program cannot change the one into the other.
Public Property Get Columns() As Integer
    Ready
    Columns = OwnColumns
End Property

Public Property Let Columns(ByVal NewColumns As Integer)
    Ready
    If NewColumns < 0 Then RaiseNumber 380
    If Not IsRaw And (NewColumns = 0 Or OwnColumns = 0) Then RaiseNumber 380
    OwnColumns = NewColumns
End Property

Public Property Get Style() As Integer
    Ready
    Style = mStyle
End Property

Friend Function TakeDesign(ByVal Name As String, ByRef Value As Variant) As Boolean
    TakeDesign = True
    Select Case Name
    Case "style": Style = Value
    Case "integralheight": IntegralHeight = Value
    Case "multiselect": MultiSelect = Value
    Case Else: TakeDesign = ListDesign(Name, Value)
    End Select
End Function

Friend Property Let Style(ByVal NewStyle As Integer)
    If NewStyle < 0 Or NewStyle > 1 Then RaiseNumber 380
    mStyle = NewStyle
End Property
