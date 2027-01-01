VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Menu: a title of a form's menu bar, or an item of a menu. One with items under it is a menu itself.
Option Explicit
Inherits GtkControl
Hides DragMode DragIcon Drag DragOver DragDrop
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru RightToLeft
Hides Container Left Top Width Height Move TabIndex TabStop CausesValidation SetFocus ZOrder Refresh MousePointer MouseIcon
Hides WhatsThisHelpID ToolTipText DblClick GotFocus LostFocus KeyDown KeyPress KeyUp MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave Validate

Private mCaption As String
Private mChecked As Boolean
Private mKeys As Long             ' Shortcut
Private mWindows As Boolean       ' WindowList: only an MDI form has such a list
Private mId As Long               ' its number in the form's GtkMenuBar
Private mRow As GtkMenuRow        ' the items under it, or Nothing
Private mTimer As Long            ' it was chosen: Click comes when GTK is done with that
Private mBlock As LongLong

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mCaption = "": mChecked = False: mKeys = 0: mWindows = False: mId = 0
    Set mRow = Nothing
End Sub

' (A new element of a control array is as visible as the first one, and has no shortcut.)
Friend Sub CopyFrom(ByVal Other As GtkControl)
    Dim o As GtkMenu
    CopyControl Other
    Set o = Other
    mCaption = o.Caption: mChecked = o.IsChecked
    OwnShown = o.OwnShown
End Sub

Friend Property Get TakesTab() As Boolean
End Property

Friend Property Get Id() As Long
    Id = mId
End Property

Friend Property Get Row() As GtkMenuRow
    Set Row = mRow
End Property

' Its items, with the first of them to come.
Friend Function RowNow() As GtkMenuRow
    If mRow Is Nothing Then Set mRow = New GtkMenuRow: mRow.Start
    Set RowNow = mRow
End Function

Friend Property Get IsChecked() As Boolean
    IsChecked = mChecked
End Property

Friend Property Get KeysNow() As Long
    KeysNow = mKeys
End Property

' A line between items.
Friend Property Get IsBar() As Boolean
    IsBar = mCaption = "-" And mRow Is Nothing
End Property

' What it stands in.
Private Function Around1() As GtkMenuRow
    Dim m As GtkMenu
    If BoxAddress = FormAddress Then Set Around1 = GtkFormAt(FormAddress).Menus.Top: Exit Function
    Set m = GtkControlAt(BoxAddress)
    Set Around1 = m.RowNow()
End Function

Friend Sub Build()
    Dim b As GtkMenuBar
    Widget = 1                                                  ' (it is there; GTK makes what is seen from the model)
    Set b = GtkFormAt(FormAddress).BarNow()
    mId = b.Join(Me)
    Around1.Add Me
    Changed
End Sub

Friend Sub Ended()
    If mTimer <> 0 Then TimeEnds mTimer, mBlock: mTimer = 0
    Set mRow = Nothing
    mId = 0
End Sub

Friend Sub Vanish()
    Dim r As GtkMenuRow, b As GtkMenuBar
    Set r = Around1()
    r.Drop Me
    Set b = GtkFormAt(FormAddress).Menus
    b.Leave mId
    b.Ask
    FormGone
End Sub

' GTK has to show another text or state of it.
Private Sub Changed()
    If IsRaw Or mId = 0 Then Exit Sub
    Around1.IsStale = True
    GtkFormAt(FormAddress).Menus.Ask
End Sub

Friend Sub EnabledChanged()
    Changed
End Sub

Friend Sub ShownChanged()
    Changed
End Sub

Friend Sub LooksChanged()
End Sub

Friend Sub PutPointer()
End Sub

Friend Function Signal(ByVal What As GtkSignals, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal X As Double, ByVal Y As Double) As Long
    Select Case What
    Case sgActivated
        Chosen
    Case sgTimer
        mTimer = 0
        SysFree mBlock
        GtkFormAt(FormAddress).Menus.Pending = False
        If IsOn Then RaiseClick
    End Select
End Function

Friend Sub Chosen()
    If mTimer <> 0 Then Exit Sub
    GtkFormAt(FormAddress).Menus.Pending = True
    mTimer = TimeStart(ObjPtr(Me), IIf(GtkHolds, 1, 0), mBlock)         ' (one with a time comes after a wait)
End Sub

' ---------------------------------------------------------------- the members

Public Property Get [_Default]() As Boolean
Attribute [_Default].VB_UserMemId = 0
    [_Default] = Enabled
End Property

Public Property Let [_Default](ByVal NewValue As Boolean)
    Enabled = NewValue
End Property

Public Property Get Caption() As String
    Ready
    Caption = mCaption
End Property

' "-" is a line; what has items, and a title, cannot be one.
Public Property Let Caption(ByVal NewCaption As String)
    Ready
    If NewCaption = "-" And Not IsRaw Then If BoxAddress = FormAddress Or Not mRow Is Nothing Then FormError 395
    mCaption = NewCaption
    If mCaption = "-" Then mChecked = False
    Changed
End Property

Public Property Get Checked() As Boolean
    Ready
    Checked = mChecked
End Property

Public Property Let Checked(ByVal NewCheck As Boolean)
    Ready
    If NewCheck And Not IsRaw Then If BoxAddress = FormAddress Or IsBar Or Not mRow Is Nothing Then FormError 387, "Checked"
    mChecked = NewCheck
    Changed
End Property

Public Property Get Shortcut() As Long
    Ready
    Shortcut = mKeys
End Property

Public Property Let Shortcut(ByVal NewShortcut As Long)
    Ready
    If NewShortcut < 0 Or NewShortcut > vbMenuAccelAltBksp Then RaiseNumber 380
    If Not IsRaw And NewShortcut <> 0 Then If BoxAddress = FormAddress Or IsBar Or Not mRow Is Nothing Then FormError 387, "Shortcut"
    mKeys = NewShortcut
    Changed
End Property

Public Property Get WindowList() As Boolean
    Ready
    WindowList = mWindows
End Property

Friend Property Let WindowList(ByVal NewValue As Boolean)
    mWindows = NewValue
End Property

Friend Property Let NegotiatePosition(ByVal NewPlace As Long)
End Property

' The keys of its shortcut as GTK writes them.
Friend Function KeysText() As String
    Dim k As Long
    k = mKeys
    Select Case k
    Case 1 To 26: KeysText = "<Control>" & Chr$(96 + k)
    Case 27 To 70
        KeysText = Choose((k - 27) \ 11 + 1, "", "<Control>", "<Shift>", "<Shift><Control>") & "F"
        k = (k - 27) Mod 11 + 1
        If k > 9 Then k = k + 1
        KeysText = KeysText & k
    Case 71: KeysText = "<Control>Insert"
    Case 72: KeysText = "<Shift>Insert"
    Case 73: KeysText = "Delete"
    Case 74: KeysText = "<Shift>Delete"
    Case 75: KeysText = "<Alt>BackSpace"
    End Select
End Function
