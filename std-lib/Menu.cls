VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "Fixed", "NegotiatePosition WindowList"
' VB6's Menu (vb6-lang/20-forms.md "Menus"): a title of a form's menu bar, or an item of a menu. One with items under it is a menu itself.
Option Explicit
Inherits Control
Hides Appearance BackColor ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru RightToLeft
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Hides DragMode DragIcon Drag DragOver DragDrop
Hides Container Left Top Width Height Move TabIndex TabStop CausesValidation SetFocus ZOrder Refresh hWnd MousePointer MouseIcon
Hides WhatsThisHelpID ToolTipText DblClick GotFocus LostFocus KeyDown KeyPress KeyUp CompositionBegin CompositionChange CompositionEnd MouseDown MouseMove MouseUp MouseWheel MouseTilt MouseEnter MouseLeave MouseHover MouseCancel TouchDown TouchMove TouchUp TouchCancel Zoom Rotate ContextMenu Help WindowMessage ShowWhatsThis Validate

' The mouse or a key is on it while its menu is open. (VB6 has no such event.)
Public Event Highlight()

Private mCaption As String
Private mChecked As Boolean
Private mKeys As Long             ' Shortcut
Private mWindows As Boolean       ' WindowList
Private mId As Long               ' its number in the form's MenuBar
Private mPlaceAmong As Long       ' NegotiatePosition
Private mRow As MenuRow           ' the items under it, or Nothing

Friend Sub Reset()
    ResetShared vbButtonText, vbButtonFace
    mCaption = "": mChecked = False: mKeys = 0: mWindows = False: mId = 0
    Set mRow = Nothing
End Sub

' (A new element of a control array is as visible as the first one, and has no shortcut.)
Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As Menu
    CopyControl Other
    Set o = Other
    mCaption = o.Caption: mChecked = o.IsChecked
    OwnShown = o.OwnShown
End Sub

Friend Property Get TakesTab() As Boolean
End Property

Friend Property Get ListRank() As Long
    ListRank = 2
End Property

Friend Property Get MayStandFree() As Boolean
    MayStandFree = True
End Property

Friend Property Get ListsWindows() As Boolean
    ListsWindows = mWindows And Not IsGone
End Property

Friend Property Get Id() As Long
    Id = mId
End Property

Friend Property Get Row() As MenuRow
    Set Row = mRow
End Property

Friend Property Get IsChecked() As Boolean
    IsChecked = mChecked
End Property

Friend Property Get KeysNow() As Long
    KeysNow = mKeys
End Property

Friend Sub RaiseHighlight()
    RaiseEvent Highlight
End Sub

' A line between items.
Friend Property Get IsBar() As Boolean
    IsBar = mCaption = "-" And mRow Is Nothing
End Property

Friend Function ShownText() As String
    If IsBar Then Exit Function
    ShownText = mCaption
    If mKeys <> 0 Then ShownText = mCaption & vbTab & KeysText(mKeys)
End Function

' What it stands in.
Private Function Around1() As MenuRow
    Dim m As Menu, f As Form, b As MenuBar
    Set f = FormObject(FormAddress)
    If BoxAddress = FormAddress Then
        Set b = f.Menus
        Set Around1 = b.Top
    Else
        Set m = ControlAt(BoxAddress)
        Set Around1 = m.RowNow()
    End If
End Function

' Its items, with the first of them to come.
Friend Function RowNow() As MenuRow
    If mRow Is Nothing Then Set mRow = New MenuRow: mRow.Start 0
    Set RowNow = mRow
End Function

Friend Sub Build()
    Dim f As Form, b As MenuBar
    Set f = FormObject(FormAddress)
    Set b = f.Menus
    If b Is Nothing Then
        Set b = New MenuBar
        b.Start FormAddress
        Set f.Menus = b
    End If
    mId = b.Join(Me)
    If mWindows Then If mRow Is Nothing Then Set mRow = RowNow()
    Around1.Add Me
    If Not f.IsMaking Then Around1.Fit: b.ShowBar
End Sub

Friend Sub FormGone()
    Set mRow = Nothing
    mId = 0
    If ByCode Then IsGone = True
End Sub

Friend Sub Vanish()
    Dim r As MenuRow, b As MenuBar
    Set r = Around1()
    r.Drop Me
    r.Fit
    Set b = FormObject(FormAddress).Menus
    b.Leave mId
    b.ShowBar
    mId = 0
    IsGone = True
End Sub

' Windows shows another text or state of it.
Private Sub Changed()
    Dim b As MenuBar
    If IsRaw Or mId = 0 Then Exit Sub
    Set b = FormObject(FormAddress).Menus
    If FormObject(FormAddress).IsMaking Then Exit Sub
    Around1.Change Me
    If BoxAddress = FormAddress Then b.ShowBar
End Sub

Friend Sub EnabledChanged()
    Changed
End Sub

Friend Sub ShownChanged()
    Dim b As MenuBar
    If IsRaw Or mId = 0 Then Exit Sub
    Around1.Fit
    If BoxAddress <> FormAddress Then Exit Sub
    Set b = FormObject(FormAddress).Menus
    b.ShowBar
End Sub

' Its items at a place of the screen, for the form From; Click of the chosen one comes before this returns.
Friend Sub OpenPopup(ByVal From As Form, ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Default As Control)
    Dim n As Long, was As LongLong, b As MenuBar, d As Menu
    If mRow Is Nothing Then FormError 428
    If Not Default Is Nothing Then
        If Not TypeOf Default Is Menu Then FormError 427
        Set d = Default
        Win32.SetMenuDefaultItem mRow.Handle, d.Id, 0
    End If
    Set b = FormObject(FormAddress).Menus
    was = PopupForm
    PopupForm = FormAddress
    n = Win32.TrackPopupMenu(mRow.Handle, (Flags And 127) Or 256, X, Y, 0, From.Handle, 0)      ' TPM_RETURNCMD
    PopupForm = was
    If Not d Is Nothing Then If Not mRow Is Nothing Then Win32.SetMenuDefaultItem mRow.Handle, -1, 0
    If n <> 0 Then b.Chosen n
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

' "-" is a line. (VB6 takes that in the menu editor only.) What has items, and a title, cannot be one.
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

' (VB6 knows it in the menu editor only.)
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
    mPlaceAmong = NewPlace
End Property

' Where it stands among the menus of an object that is active in place on its form: 0 nowhere, 1 left, 2 in the middle, 3 right.
Friend Property Get PlaceAmong() As Long
    PlaceAmong = mPlaceAmong
End Property

' The keys of a shortcut as the menu shows them.
Private Function KeysText(ByVal Keys As Long) As String
    Select Case Keys
    Case 1 To 26: KeysText = "Ctrl+" & Chr$(64 + Keys)
    Case 27 To 37: KeysText = FKey(Keys - 27)
    Case 38 To 48: KeysText = "Ctrl+" & FKey(Keys - 38)
    Case 49 To 59: KeysText = "Shift+" & FKey(Keys - 49)
    Case 60 To 70: KeysText = "Shift+Ctrl+" & FKey(Keys - 60)
    Case 71: KeysText = "Ctrl+Ins"
    Case 72: KeysText = "Shift+Ins"
    Case 73: KeysText = "Del"
    Case 74: KeysText = "Shift+Del"
    Case 75: KeysText = "Alt+Bksp"
    End Select
End Function

' F1 to F9, F11, F12.
Private Function FKey(ByVal Place As Long) As String
    FKey = "F" & CStr(Place + 1 - (Place > 8))
End Function
