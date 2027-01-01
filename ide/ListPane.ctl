VERSION 5.00
Begin VB.UserControl ListPane
   AutoRedraw      =   -1  'True
   ClientHeight    =   2400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3600
   MousePointer    =   1  'Arrow
   ScaleHeight     =   160
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   240
   Begin VB.TextBox Editor
      Appearance      =   0  'Flat
      Height          =   255
      Left            =   120
      MousePointer    =   3  'I-Beam
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   1800
      Visible         =   0   'False
      Width           =   1200
   End
End
Attribute VB_Name = "ListPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A pane with a title and rows in columns, as a tree if wanted: the project, the properties, mistakes, variables, watches, calls.
Option Explicit

Public Event RowPicked(ByVal Index As Long)
Public Event RowOpened(ByVal Index As Long)           ' a double click or Enter
Public Event RowToggled(ByVal Index As Long)          ' the box with + or -
Public Event RowEdited(ByVal Index As Long, ByVal Text As String)
Public Event RowTyped(ByVal Index As Long, ByVal Text As String)      ' while the value of a row of RB_LIVE is typed
Public Event ButtonAsked(ByVal Index As Long)         ' the button beside the value
Public Event RowCleared(ByVal Index As Long)          ' Del on a row of RB_FIXED
Public Event MenuAsked(ByVal Index As Long)
Public Event CloseAsked()
Public Event FocusGone()
Public Event KeyAsked(ByRef KeyCode As Integer, ByVal Shift As Integer)

Public EditColumn As Long              ' this column can be changed by a click on it or F2; -1: none
Public Empty1 As String                ' what stands there when there is no row
Public OneClick As Boolean             ' a list that drops down: the row under the mouse is the chosen one, and one click opens it

' What a row has beside its value
Public Enum RowButtons
    RB_LIST = 1                        ' a button with an arrow
    RB_DOTS = 2                        ' a button with three dots
    RB_FIXED = 4                       ' the value is not typed
    RB_LIVE = 8                        ' RowTyped tells every letter
    RB_BOLD = 16                       ' the row stands out
    RB_PALE = 32                       ' and here its icon has the colour of the text
End Enum

Private mTitle As String, mCanClose As Boolean
Private mHeads() As String, mParts() As Long, mColumns As Long, mShowsHeads As Boolean
Private mText() As String, mLevel() As Long, mState() As Long, mIcon() As String, mKey() As String, mTint() As Long, mButton() As Long
Private mCount As Long, mChosen As Long, mChosenKey As String, mTop As Long
Private mRowHigh As Long, mTitleHigh As Long, mRows As Long
Private mBar As BarPart, mPress As Long, mFocused As Boolean, mFilling As Boolean, mEditing As Long, mSizing As Long

Private Sub UserControl_Initialize()
    UserControl.Font.Name = UiFace: UserControl.Font.Size = UiPoints
    Set mBar = New BarPart
    ReDim mText(0 To 63): ReDim mLevel(0 To 63): ReDim mState(0 To 63): ReDim mIcon(0 To 63): ReDim mKey(0 To 63): ReDim mTint(0 To 63): ReDim mButton(0 To 63)
    ReDim mHeads(0 To 7): ReDim mParts(0 To 7)
    mColumns = 1: mParts(0) = 100
    mChosen = -1: mEditing = -1: EditColumn = -1: mSizing = -1
End Sub

Public Property Let Title(ByVal Text As String)
    If mTitle <> Text Then mTitle = Text: Draw
End Property

Public Property Let CanClose(ByVal Yes As Boolean)
    mCanClose = Yes
End Property

' The columns: their names with | between them, and how many hundredths of the width each one has.
Public Sub SetColumns(ByVal Names As String, ByVal Parts As String, ByVal ShowsHeads As Boolean)
    Dim w() As String, v() As String, k As Long
    w = Split(Names, "|"): v = Split(Parts, "|")
    mColumns = UBound(w) + 1
    For k = 0 To mColumns - 1
        mHeads(k) = w(k): mParts(k) = Val(v(k))
    Next
    mShowsHeads = ShowsHeads
End Sub

' ---------------------------------------------------------------- rows

Public Sub BeginRows()
    If mChosen >= 0 And mChosen < mCount Then mChosenKey = mKey(mChosen)
    mFilling = True
    StopEdit False
    mFilling = False
    mCount = 0
End Sub

' Text: the columns with a Tab between them. State: 0 a leaf, 1 closed, 2 open. Key: the row is known by it when the list is made again.
Public Sub AddRow(ByVal Text As String, Optional ByVal Level As Long, Optional ByVal State As Long, Optional ByVal IconName As String, Optional ByVal Key As String, Optional ByVal Tint As Long = -1, Optional ByVal Buttons As Long)
    If mCount > UBound(mText) Then
        ReDim Preserve mText(0 To 2 * mCount): ReDim Preserve mLevel(0 To 2 * mCount): ReDim Preserve mState(0 To 2 * mCount)
        ReDim Preserve mIcon(0 To 2 * mCount): ReDim Preserve mKey(0 To 2 * mCount): ReDim Preserve mTint(0 To 2 * mCount): ReDim Preserve mButton(0 To 2 * mCount)
    End If
    mText(mCount) = Text: mLevel(mCount) = Level: mState(mCount) = State: mIcon(mCount) = IconName: mKey(mCount) = Key: mTint(mCount) = Tint: mButton(mCount) = Buttons
    mCount = mCount + 1
End Sub

Public Sub EndRows()
    Dim k As Long
    mChosen = -1
    If mChosenKey <> "" Then
        For k = 0 To mCount - 1
            If mKey(k) = mChosenKey Then mChosen = k: Exit For
        Next
    End If
    Draw
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get RowKey(ByVal Index As Long) As String
    If Index >= 0 And Index < mCount Then RowKey = mKey(Index)
End Property

Public Property Get RowText(ByVal Index As Long, ByVal Column As Long) As String
    Dim w() As String
    If Index < 0 Or Index >= mCount Then Exit Property
    w = Split(mText(Index), vbTab)
    If Column <= UBound(w) Then RowText = w(Column)
End Property

Public Property Get RowState(ByVal Index As Long) As Long
    If Index >= 0 And Index < mCount Then RowState = mState(Index)
End Property

Public Property Get ColumnLeft(ByVal Column As Long) As Long
    ColumnLeft = ColumnX(Column)
End Property

Public Property Get Editing() As Boolean
    Editing = (mEditing >= 0)
End Property

' The place of a row in this control, in dots.
Public Sub RowPlace(ByVal Index As Long, ByRef Top1 As Long, ByRef High As Long)
    Measure
    Top1 = HeadBottom + (Index - mTop) * mRowHigh
    High = mRowHigh
End Sub

' How high it must be for Rows rows.
Public Function HighFor(ByVal Rows As Long) As Long
    Measure
    HighFor = HeadBottom + Rows * mRowHigh
End Function

Private Function ButtonWide(ByVal Index As Long) As Long
    If (mButton(Index) And (RB_LIST Or RB_DOTS)) <> 0 Then ButtonWide = mRowHigh
End Function

Public Property Get Chosen() As Long
    Chosen = mChosen
End Property

Public Property Let Chosen(ByVal Index As Long)
    mChosen = Index
    If Index >= 0 And Index < mCount Then mChosenKey = mKey(Index) Else mChosenKey = ""
    IntoView
    Draw
End Property

Public Sub PickKey(ByVal Key As String)
    Dim k As Long
    For k = 0 To mCount - 1
        If mKey(k) = Key Then
            If mChosen <> k Then Chosen = k
            Exit Sub
        End If
    Next
End Sub

' Rolls so that the last rows are seen, or as many of them as fit from First on.
Public Sub ShowFrom(ByVal First As Long)
    Measure
    If First < 0 Or First >= mCount Then Exit Sub
    mTop = mCount - mRows
    If mTop > First Then mTop = First
    If mTop < 0 Then mTop = 0
    Draw
End Sub

Private Sub IntoView()
    If mChosen < 0 Then Exit Sub
    Measure
    If mChosen < mTop Then mTop = mChosen
    If mChosen >= mTop + mRows Then mTop = mChosen - mRows + 1
End Sub

' ---------------------------------------------------------------- drawing

Private Sub Measure()
    mRowHigh = TextHeight("Ag") + Dp(5)
    mTitleHigh = IIf(mTitle = "", 0, mRowHigh + Dp(1))
    mRows = (ScaleHeight - HeadBottom) \ mRowHigh
    If mRows < 1 Then mRows = 1
    mBar.Length = ScaleHeight - HeadBottom
    mBar.Total = mCount: mBar.Page = mRows
    mBar.Value = mTop: mTop = mBar.Value
End Sub

Private Function HeadBottom() As Long
    HeadBottom = mTitleHigh + IIf(mShowsHeads, mRowHigh, 0)
End Function

Private Function ListWide() As Long
    ListWide = ScaleWidth - IIf(mBar.Needed, Dp(12), 0)
End Function

Private Function ColumnX(ByVal Column As Long) As Long
    Dim k As Long, s As Long
    For k = 0 To Column - 1: s = s + mParts(k): Next
    ColumnX = ListWide * s \ 100
End Function

Public Sub Draw()
    Dim r As Long, k As Long, y As Long, x As Long, w() As String, c As Long, ink As Long, x2 As Long
    Measure
    Fill 0, 0, ScaleWidth, ScaleHeight, cPaper
    If mTitleHigh > 0 Then
        Fill 0, 0, ScaleWidth, mTitleHigh, cHeading
        UserControl.Font.Bold = True
        Write1 Dp(6), Dp(3), Fitting(mTitle, ScaleWidth - Dp(30)), IIf(mFocused, cNavy, cInk)
        UserControl.Font.Bold = False
        If mCanClose Then
            x = ScaleWidth - Dp(16): y = mTitleHigh \ 2
            Line (x, y - Dp(4))-(x + Dp(9), y + Dp(5)), cSoft
            Line (x + Dp(8), y - Dp(4))-(x - 1, y + Dp(5)), cSoft
        End If
    End If
    If mShowsHeads Then
        Fill 0, mTitleHigh, ScaleWidth, mTitleHigh + mRowHigh, cFace
        For c = 0 To mColumns - 1
            Write1 ColumnX(c) + Dp(6), mTitleHigh + Dp(2), mHeads(c), cSoft
            If c > 0 Then Fill ColumnX(c), mTitleHigh + Dp(3), ColumnX(c) + 1, mTitleHigh + mRowHigh - Dp(3), cEdge
        Next
        Fill 0, mTitleHigh + mRowHigh - 1, ScaleWidth, mTitleHigh + mRowHigh, cEdge
    End If
    If mCount = 0 And Empty1 <> "" Then Write1 Dp(8), HeadBottom + Dp(4), Empty1, cSoft
    For r = 0 To mRows
        k = mTop + r
        If k >= mCount Then Exit For
        y = HeadBottom + r * mRowHigh
        If k = mChosen Then Fill 0, y, ListWide, y + mRowHigh, IIf(mFocused, cChosen, cHover)
        w = Split(mText(k), vbTab)
        ink = IIf(mTint(k) = -1, cInk, mTint(k))
        If (mButton(k) And RB_BOLD) <> 0 Then UserControl.Font.Bold = True
        For c = 0 To mColumns - 1
            x = ColumnX(c) + Dp(6): x2 = ColumnX(c + 1)
            If c = 0 Then
                x = x + mLevel(k) * Dp(16)
                If mState(k) <> 0 Then
                    DrawBox x, y + mRowHigh \ 2 - Dp(4), mState(k) = 1
                    x = x + Dp(15)
                ElseIf HasBoxes() Then
                    x = x + Dp(15)
                End If
                If mIcon(k) <> "" And Not HasSwatch(k) Then DrawIcon mIcon(k), x - Dp(1), y + (mRowHigh - Dp(18)) \ 2, IIf((mButton(k) And RB_PALE) <> 0, ink, -1): x = x + Dp(20)
            End If
            If c = EditColumn Then If HasSwatch(k) Then DrawIcon mIcon(k), x - Dp(4), y + (mRowHigh - Dp(18)) \ 2, -1: x = x + Dp(16)
            If c <= UBound(w) Then Write1 x, y + Dp(2), Fitting(w(c), x2 - x - Dp(4) - IIf(k = mChosen And c = EditColumn, ButtonWide(k), 0)), ink
        Next
        If (mButton(k) And RB_BOLD) <> 0 Then UserControl.Font.Bold = False
        If k = mChosen And ButtonWide(k) > 0 Then DrawButton ListWide - mRowHigh, y, (mButton(k) And RB_LIST) <> 0
    Next
    If OneClick Then Line (0, 0)-(ScaleWidth - 1, ScaleHeight - 1), cSoft, B
    If mBar.Needed Then
        x = ScaleWidth - Dp(12)
        Fill x, HeadBottom, ScaleWidth, ScaleHeight, cFace
        Fill x + Dp(3), HeadBottom + mBar.ThumbAt, ScaleWidth - Dp(2), HeadBottom + mBar.ThumbAt + mBar.ThumbSize, IIf(mPress = 1, cSoft, cThumb)
    End If
End Sub

' A colour stands beside the value, any other icon before the name.
Private Function HasSwatch(ByVal Index As Long) As Boolean
    HasSwatch = EditColumn >= 0 And Left$(mIcon(Index), 1) = "="
End Function

Private Sub DrawButton(ByVal X As Long, ByVal Y As Long, ByVal Arrow As Boolean)
    Dim k As Long, m As Long
    Fill X, Y + 1, X + mRowHigh - 1, Y + mRowHigh - 1, cFace
    Line (X, Y + 1)-(X + mRowHigh - 2, Y + mRowHigh - 2), cEdge, B
    m = X + mRowHigh \ 2 - 1
    If Arrow Then
        For k = 0 To Dp(3)
            Fill m - Dp(3) + k, Y + mRowHigh \ 2 - 1 + k, m + Dp(3) - k + 1, Y + mRowHigh \ 2 + k, cInk
        Next
    Else
        For k = -1 To 1
            Fill m + k * Dp(4), Y + mRowHigh - Dp(7), m + k * Dp(4) + Dp(2), Y + mRowHigh - Dp(5), cInk
        Next
    End If
End Sub

Private Function HasBoxes() As Boolean
    Dim k As Long
    For k = 0 To mCount - 1
        If mState(k) <> 0 Then HasBoxes = True: Exit Function
    Next
End Function

Private Sub DrawBox(ByVal X As Long, ByVal Y As Long, ByVal Closed As Boolean)
    Line (X, Y)-(X + Dp(8), Y + Dp(8)), cSoft, B
    Line (X + Dp(2), Y + Dp(4))-(X + Dp(7), Y + Dp(4)), cInk
    If Closed Then Line (X + Dp(4), Y + Dp(2))-(X + Dp(4), Y + Dp(7)), cInk
End Sub

' ---------------------------------------------------------------- the mouse and the keys

Private Function RowAt(ByVal Y As Long) As Long
    RowAt = -1
    If Y < HeadBottom Then Exit Function
    RowAt = mTop + (Y - HeadBottom) \ mRowHigh
    If RowAt >= mCount Then RowAt = -1
End Function

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long, x0 As Long
    On Error GoTo Fault
    StopEdit True
    If Y < mTitleHigh Then
        If mCanClose And X > ScaleWidth - Dp(20) Then RaiseEvent CloseAsked
        Exit Sub
    End If
    If mShowsHeads And Y < HeadBottom Then
        For k = 1 To mColumns - 1
            If Abs(X - ColumnX(k)) < Dp(5) Then mSizing = k
        Next
        Exit Sub
    End If
    If mBar.Needed And X >= ScaleWidth - Dp(12) Then mPress = 1: mBar.Press Y - HeadBottom: mTop = mBar.Value: Draw: Exit Sub
    k = RowAt(Y)
    If k < 0 Then
        If Button = 2 Then RaiseEvent MenuAsked(-1)
        Exit Sub
    End If
    If mState(k) <> 0 And Button = 1 Then
        x0 = Dp(6) + mLevel(k) * Dp(16)
        If X >= x0 - Dp(4) And X < x0 + Dp(12) Then RaiseEvent RowToggled(k): Exit Sub
    End If
    If OneClick Then mPress = IIf(Button = 1, 2, 0): Chosen = k: Exit Sub
    Chosen = k
    RaiseEvent RowPicked(k)
    If k >= mCount Then Exit Sub
    If Button = 2 Then
        RaiseEvent MenuAsked(k)
    ElseIf ButtonWide(k) > 0 And X >= ListWide - mRowHigh Then
        RaiseEvent ButtonAsked(k)
    ElseIf EditColumn >= 0 Then
        If X >= ColumnX(EditColumn) And (EditColumn = mColumns - 1 Or X < ColumnX(EditColumn + 1)) Then StartEdit k
    End If
    Exit Sub
Fault:
    Oops "UserControl_MouseDown"
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long, want As Long, p As Long
    On Error GoTo Fault
    If mPress = 1 Then mBar.Drag Y - HeadBottom: mTop = mBar.Value: Draw: Exit Sub
    If mSizing > 0 Then
        p = X * 100 \ ListWide
        For k = 0 To mSizing - 2: p = p - mParts(k): Next
        k = mParts(mSizing - 1) + mParts(mSizing)
        If p < 5 Then p = 5
        If p > k - 5 Then p = k - 5
        mParts(mSizing - 1) = p: mParts(mSizing) = k - p
        Draw
        Exit Sub
    End If
    If OneClick And X < ListWide Then
        k = RowAt(Y)
        If k >= 0 And k <> mChosen And k < mTop + mRows Then Chosen = k
        Exit Sub
    End If
    want = vbArrow
    If mShowsHeads And Y >= mTitleHigh And Y < HeadBottom Then
        For k = 1 To mColumns - 1
            If Abs(X - ColumnX(k)) < Dp(5) Then want = vbSizeWE
        Next
    End If
    If MousePointer <> want Then MousePointer = want
    Exit Sub
Fault:
    Oops "UserControl_MouseMove"
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    mSizing = -1
    If mPress = 1 Then mPress = 0: mBar.Dragged = False: Draw
    If mPress = 2 Then mPress = 0: If mChosen >= 0 And RowAt(Y) = mChosen Then RaiseEvent RowOpened(mChosen)
    Exit Sub
Fault:
    Oops "UserControl_MouseUp"
End Sub

Private Sub UserControl_DblClick()
    On Error GoTo Fault
    If mChosen >= 0 And mEditing < 0 And Not OneClick Then RaiseEvent RowOpened(mChosen)
    Exit Sub
Fault:
    Oops "UserControl_DblClick"
End Sub

Private Sub UserControl_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    StopEdit True
    mTop = mTop - Delta * 3
    If mTop < 0 Then mTop = 0
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseWheel"
End Sub

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim k As Long
    On Error GoTo Fault
    RaiseEvent KeyAsked(KeyCode, Shift)
    If KeyCode = 0 Or mCount = 0 Then Exit Sub
    k = mChosen
    Select Case KeyCode
    Case vbKeyUp: k = k - 1
    Case vbKeyDown
        If Shift = 4 And k >= 0 Then
            If ButtonWide(k) > 0 Then RaiseEvent ButtonAsked(k)
            Exit Sub
        End If
        k = k + 1
    Case vbKeyPageUp: k = k - mRows
    Case vbKeyPageDown: k = k + mRows
    Case vbKeyHome: k = 0
    Case vbKeyEnd: k = mCount - 1
    Case vbKeyReturn: If k >= 0 Then RaiseEvent RowOpened(k)
        Exit Sub
    Case vbKeyDelete: If k >= 0 Then If (mButton(k) And RB_FIXED) <> 0 Then RaiseEvent RowCleared(k)
        Exit Sub
    Case vbKeyF2: If k >= 0 And EditColumn >= 0 Then StartEdit k
        Exit Sub
    Case vbKeyRight: If k >= 0 Then If mState(k) = 1 Then RaiseEvent RowToggled(k)
        Exit Sub
    Case vbKeyLeft: If k >= 0 Then If mState(k) = 2 Then RaiseEvent RowToggled(k)
        Exit Sub
    Case Else: Exit Sub
    End Select
    If k < 0 Then k = 0
    If k >= mCount Then k = mCount - 1
    Chosen = k
    RaiseEvent RowPicked(k)
    Exit Sub
Fault:
    Oops "UserControl_KeyDown"
End Sub

' Letters begin a new value.
Private Sub UserControl_KeyPress(KeyAscii As Integer)
    On Error GoTo Fault
    If KeyAscii >= 32 And EditColumn >= 0 And mChosen >= 0 Then StartTyping ChrW$(KeyAscii)
    Exit Sub
Fault:
    Oops "UserControl_KeyPress"
End Sub

Private Sub UserControl_GotFocus()
    On Error GoTo Fault
    mFocused = True
    Draw
    Exit Sub
Fault:
    Oops "UserControl_GotFocus"
End Sub

Private Sub UserControl_LostFocus()
    On Error GoTo Fault
    mFocused = False
    Draw
    RaiseEvent FocusGone
    Exit Sub
Fault:
    Oops "UserControl_LostFocus"
End Sub

' ---------------------------------------------------------------- a value is changed in its place

' The chosen row gets a new value that begins with Letter.
Public Sub StartTyping(ByVal Letter As String)
    If mChosen < 0 Then Exit Sub
    StartEdit mChosen
    If mEditing >= 0 Then Editor.SelText = Letter
End Sub

Public Sub StartEdit(ByVal Index As Long)
    Dim x1 As Long
    If (mButton(Index) And RB_FIXED) <> 0 Or mState(Index) <> 0 Then Exit Sub
    Chosen = Index
    mFilling = True
    mEditing = Index
    x1 = ColumnX(EditColumn) + IIf(HasSwatch(Index), Dp(18), 0)
    Editor.Font.Name = UiFace: Editor.Font.Size = UiPoints
    Editor.BackColor = cPaper: Editor.ForeColor = cInk
    Editor.Text = RowText(Index, EditColumn)
    mFilling = False
    Editor.Move x1, HeadBottom + (Index - mTop) * mRowHigh, ColumnX(EditColumn + 1) - x1 - ButtonWide(Index), mRowHigh
    Editor.Visible = True
    Editor.SelStart = 0: Editor.SelLength = Len(Editor.Text)
    Editor.SetFocus
End Sub

Private Sub StopEdit(ByVal Take As Boolean)
    Dim k As Long, t As String
    If mEditing < 0 Then Exit Sub
    k = mEditing: t = Editor.Text
    mEditing = -1
    Editor.Visible = False
    If Not Take And Not mFilling And k < mCount Then If (mButton(k) And RB_LIVE) <> 0 And t <> RowText(k, EditColumn) Then RaiseEvent RowTyped(k, RowText(k, EditColumn))
    If Take And k < mCount Then If t <> RowText(k, EditColumn) Then RaiseEvent RowEdited(k, t)
End Sub

Private Sub Editor_Change()
    On Error GoTo Fault
    If mFilling Or mEditing < 0 Then Exit Sub
    If (mButton(mEditing) And RB_LIVE) <> 0 Then RaiseEvent RowTyped(mEditing, Editor.Text)
    Exit Sub
Fault:
    Oops "Editor_Change"
End Sub

' A double click takes the next value of a list.
Private Sub Editor_DblClick()
    Dim k As Long
    On Error GoTo Fault
    k = mEditing
    If k < 0 Then Exit Sub
    If (mButton(k) And RB_LIST) = 0 Then Exit Sub
    StopEdit False
    RaiseEvent RowOpened(k)
    Exit Sub
Fault:
    Oops "Editor_DblClick"
End Sub

Private Sub Editor_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim k As Long
    On Error GoTo Fault
    If KeyCode = vbKeyReturn Then StopEdit True: UserControl.SetFocus
    If KeyCode = vbKeyEscape Then StopEdit False: UserControl.SetFocus
    ' (as VB6: the arrows go to another property)
    If (KeyCode = vbKeyUp Or KeyCode = vbKeyDown) And Shift = 0 And mEditing >= 0 Then
        k = mEditing + IIf(KeyCode = vbKeyUp, -1, 1)
        KeyCode = 0
        StopEdit True
        UserControl.SetFocus
        If k >= 0 And k < mCount Then Chosen = k: RaiseEvent RowPicked(k)
    End If
    Exit Sub
Fault:
    Oops "Editor_KeyDown"
End Sub

Private Sub Editor_KeyPress(KeyAscii As Integer)
    On Error GoTo Fault
    If KeyAscii = 13 Or KeyAscii = 27 Then KeyAscii = 0
    Exit Sub
Fault:
    Oops "Editor_KeyPress"
End Sub

Private Sub Editor_LostFocus()
    On Error GoTo Fault
    StopEdit True
    Exit Sub
Fault:
    Oops "Editor_LostFocus"
End Sub

Private Sub UserControl_Resize()
    On Error GoTo Fault
    StopEdit True
    Draw
    Exit Sub
Fault:
    Oops "UserControl_Resize"
End Sub

' ---------------------------------------------------------------- strokes (the same in every control that draws itself)

Private Sub Fill(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    If X2 > X1 And Y2 > Y1 Then Line (X1, Y1)-(X2 - 1, Y2 - 1), Color, BF
End Sub

Private Sub Write1(ByVal X As Long, ByVal Y As Long, ByVal Text As String, ByVal Color As Long)
    CurrentX = X: CurrentY = Y
    ForeColor = Color
    Print Text;
End Sub

Private Function Fitting(ByVal Text As String, ByVal Wide As Long) As String
    Dim n As Long
    Fitting = Text
    If TextWidth(Text) <= Wide Then Exit Function
    For n = Len(Text) - 1 To 1 Step -1
        If TextWidth(Left$(Text, n) & "...") <= Wide Then Fitting = Left$(Text, n) & "...": Exit Function
    Next
    Fitting = ""
End Function

' An icon of Theme.IconOf, all in one colour when Tint is not -1.
Private Sub DrawIcon(ByVal Name As String, ByVal X As Long, ByVal Y As Long, ByVal Tint As Long)
    Dim w() As String, v() As String, k As Long, i As Long, n(0 To 3) As Long, c As Long, d As Long
    w = Split(IconOf(Name), " ")
    c = IIf(Tint = -1, cInk, Tint)
    For k = 0 To UBound(w)
        v = Split(Mid$(w(k), 2) & ",0,0,0", ",")
        ' (a colour is not a length: made larger for the screen, a system colour would not fit a Long)
        If Left$(w(k), 1) <> "=" Then For i = 0 To 3: n(i) = Dp(Val(v(i))): Next
        Select Case Left$(w(k), 1)
        Case "#": If Tint = -1 Then c = IconTint(Val(v(0)))
        Case "="
            ' a colour: = and its number
            Fill X + Dp(2), Y + Dp(3), X + Dp(16), Y + Dp(15), cSoft
            Fill X + Dp(3), Y + Dp(4), X + Dp(15), Y + Dp(14), Val(v(0))
        Case "l": Line (X + n(0), Y + n(1))-(X + n(2), Y + n(3)), c: PSet (X + n(2), Y + n(3)), c
        Case "b": Line (X + n(0), Y + n(1))-(X + n(2), Y + n(3)), c, B
        Case "f": Fill X + n(0), Y + n(1), X + n(2) + 1, Y + n(3) + 1, c
        Case "c": FillStyle = 1: Circle (X + n(0), Y + n(1)), n(2), c
        Case "d": FillStyle = 0: FillColor = c: Circle (X + n(0), Y + n(1)), n(2), c: FillStyle = 1
        Case "t"
            d = (n(2) - n(1)) \ 2
            For i = 0 To d
                Fill X + n(0) + i, Y + n(1) + i, X + n(0) + i + 1, Y + n(2) - i + 1, c
                If i < d Then Fill X + n(0) + i + 1, Y + n(1) + i + 1, X + n(0) + i + 2, Y + n(2) - i, c
            Next
        End Select
    Next
End Sub
