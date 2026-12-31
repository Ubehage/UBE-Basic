VERSION 5.00
Begin VB.UserControl PropPane 
   AutoRedraw      =   -1  'True
   ClientHeight    =   4500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3900
   MousePointer    =   1  'Arrow
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   260
   Begin VB.TextBox Lines1 
      Appearance      =   0  'Flat
      Height          =   1200
      Left            =   1200
      MousePointer    =   3  'I-Beam
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   1200
      Visible         =   0   'False
      Width           =   2400
   End
   Begin UBEIde.ListPane Drop 
      Height          =   1200
      Left            =   600
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   1800
      Visible         =   0   'False
      Width           =   2400
   End
   Begin VB.PictureBox ColorPad 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      Height          =   1800
      Left            =   1200
      ScaleHeight     =   118
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   158
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   1200
      Visible         =   0   'False
      Width           =   2400
   End
   Begin UBEIde.ListPane Rows 
      Height          =   2700
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   900
      Width           =   3900
   End
End
Attribute VB_Name = "PropPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The Properties window: of what is selected on a form, or a few rows about a module without one (ide/DESIGN.md "The windows").
Option Explicit

Public Event Said(ByVal Text As String)                                ' what is wrong with a value
Public Event BeforeChange(ByRef Cancel As Boolean)
Public Event PlainEdited(ByVal Key As String, ByVal Text As String)    ' a row that ShowPlan was given
Public Event FormNaming(ByVal Text As String, ByRef Problem As String)
Public Event UndoAsked(ByVal Again As Boolean)
Public Event FontAsked(ByVal Name As String)
Public Event CustomAsked()                                             ' the property pages of the control
Public Event PictureAsked(ByVal Name As String)
Public Event PagesAsked()
Public Event FormatAsked()
Public Event CloseAsked()

Private Const PK_PLAIN As Long = 100          ' a row that ShowPlan was given
' What hangs open
Private Const DROP_NONE As Long = 0
Private Const DROP_OBJECTS As Long = 1
Private Const DROP_VALUES As Long = 2
Private Const DROP_LINES As Long = 3
Private Const DROP_COLORS As Long = 4

Private mDesign As Designer, mPlain As String
Private mRowName() As String, mRowKind() As Long, mRowValues() As String, mRowCount As Long
Private mObjects As Collection
Private mGroups As Boolean                ' categorized
Private mShut As String                   ' "|Data|": the groups that are closed
Private mOpen As Long, mOpenRow As Long, mSystem As Boolean
Private mClosedRow As Long, mClosedAt As Double
Private mTyping As Long                   ' counts, so that the letters of one value are one step for Undo
Private mBusy As Boolean

Private Sub UserControl_Initialize()
    UserControl.Font.Name = UiFace: UserControl.Font.Size = UiPoints
    ReDim mRowName(0 To 0): ReDim mRowKind(0 To 0): ReDim mRowValues(0 To 0)
    mClosedRow = -1
    Rows.SetColumns "Property|Value", "45|55", False
    Rows.EditColumn = 1
    Drop.OneClick = True
End Sub

Public Property Get Categorized() As Boolean
    Categorized = mGroups
End Property

Public Property Let Categorized(ByVal Yes As Boolean)
    mGroups = Yes
End Property

' ---------------------------------------------------------------- what it shows

' Plan: the form, or Nothing. Plain: rows that the caller answers for: key, value, the values to choose from with | between them; a Tab between
' these and a line end after each row.
Public Sub ShowPlan(ByVal Plan As Designer, ByVal Plain As String)
    If Rows.Editing And Plan Is mDesign Then Exit Sub
    If Not Plan Is mDesign Then CloseDrop False
    Set mDesign = Plan
    mPlain = Plain
    Refresh1
End Sub

Private Sub Note(ByVal Name As String, ByVal Kind As Long, ByVal Values As String)
    If mRowCount > UBound(mRowName) Then ReDim Preserve mRowName(0 To 2 * mRowCount): ReDim Preserve mRowKind(0 To 2 * mRowCount): ReDim Preserve mRowValues(0 To 2 * mRowCount)
    mRowName(mRowCount) = Name: mRowKind(mRowCount) = Kind: mRowValues(mRowCount) = Values
    mRowCount = mRowCount + 1
End Sub

Private Sub Refresh1()
    Dim list As Collection, it As FormItem, k As Long, info As PropInfo, first As FormItem, cls As String, names() As String, kinds() As Long, vals() As String, n As Long
    Dim g As Variant, w() As String, v() As String, s As String, p As Long, isIt As Boolean, other As PropInfo
    ReDim names(0 To 0): ReDim kinds(0 To 0): ReDim vals(0 To 0)
    Set list = New Collection
    If Not mDesign Is Nothing Then
        For k = 1 To mDesign.PickedCount: list.Add mDesign.PickedAt(k): Next
        If list.Count = 0 Then list.Add mDesign.Root
        Set first = list(1)
        cls = ClassOf(first)
        If list.Count = 1 Then AddTo names, kinds, vals, n, "(Name)", PK_NAME, ""
    End If
    If mDesign Is Nothing Or first Is Nothing Then
        isIt = True
    ElseIf first Is mDesign.Root Then
        isIt = True
    End If
    If isIt Then
        w = Split(mPlain, vbCrLf)
        For k = 0 To UBound(w)
            v = Split(w(k) & vbTab & vbTab, vbTab)
            If v(0) = "(Name)" And Not mDesign Is Nothing Then
            ElseIf v(0) <> "" Then
                AddTo names, kinds, vals, n, v(0), PK_PLAIN, v(2)
            End If
        Next
    End If
    If Not first Is Nothing Then
        For k = 0 To PropCount(cls) - 1
            info = PropAt(cls, k)
            isIt = Not IsHidden(info.Name)
            For Each it In list
                If Not isIt Then Exit For
                If Not it Is first Then
                    isIt = FindProp(ClassOf(it), info.Name, other)
                    If isIt Then isIt = (other.Kind = info.Kind And other.Values = info.Values And info.Kind <> PK_INDEX)
                End If
            Next
            If isIt Then
                s = info.Values
                If info.Kind = PK_LINES Then If first.Num("MultiLine", 0) = 0 Then info.Kind = PK_TEXT
                AddTo names, kinds, vals, n, info.Name, info.Kind, s
            End If
        Next
        ' of a library's control that is not known yet: what the file has
        If cls = "*" And list.Count = 1 Then
            For k = 0 To first.Count - 1
                s = first.Raw(k)
                p = InStr(s, "=")
                If p > 0 And Left$(LTrim$(s), 13) <> "BeginProperty" Then
                    s = Trim$(Left$(s, p - 1))
                    If Left$(s, 1) <> "_" And Not FindProp("*", s, info) Then AddTo names, kinds, vals, n, s, PK_TEXT, ""
                End If
            Next
        End If
    End If
    ' the rows
    mRowCount = 0
    Rows.BeginRows
    If mGroups And Not mDesign Is Nothing Then
        For Each g In GroupsOf(names, n)
            isIt = False
            For k = 0 To n - 1
                If GroupFor(names(k)) = g Then
                    If Not isIt Then
                        isIt = True
                        p = IIf(InStr(mShut, "|" & g & "|") > 0, 1, 2)
                        Note g, 0, ""
                        Rows.AddRow CStr(g), 0, p, "", "group " & g, cNavy
                    End If
                    If p = 2 Then PutRow names(k), kinds(k), vals(k), list
                End If
            Next
        Next
    Else
        For k = 0 To n - 1
            PutRow names(k), kinds(k), vals(k), list
        Next
    End If
    Rows.EndRows
    Draw
End Sub

' The groups in the order of the alphabet, with those that a control has made for itself.
Private Function GroupsOf(ByRef Names() As String, ByVal N As Long) As Collection
    Dim g As Variant, k As Long, i As Long, s As String, all As Collection
    Set all = New Collection
    Set GroupsOf = all
    For Each g In Array("Appearance", "Behavior", "Data", "DDE", "Font", "List", "Misc", "Position", "Scale"): all.Add g: Next
    For k = 0 To N - 1
        s = GroupFor(Names(k))
        For i = 1 To all.Count
            If StrComp(all(i), s, vbTextCompare) >= 0 Then Exit For
        Next
        If i > all.Count Then
            all.Add s
        ElseIf all(i) <> s Then
            all.Add s, , i
        End If
    Next
End Function

Private Function GroupFor(ByVal Name As String) As String
    Dim info As PropInfo
    If OwnInfo(Name, info) Then If info.Group <> "" Then GroupFor = info.Group: Exit Function
    GroupFor = GroupOf(Name)
End Function

' Name is a property that only the selected control knows.
Private Function OwnInfo(ByVal Name As String, ByRef Info As PropInfo) As Boolean
    If mDesign Is Nothing Then Exit Function
    If mDesign.Lead.OwnClass1 <> "" Then Exit Function
    If FindProp(BookName(mDesign.Lead), Name, Info) Then OwnInfo = Info.IsOwn
End Function

Private Function ClassOf(ByVal It As FormItem) As String
    ClassOf = BookName(It)
End Function

Private Function IsHidden(ByVal Name As String) As Boolean
    IsHidden = InStr("|ClientHeight|ClientLeft|ClientTop|ClientWidth|LockControls|OleObjectBlob|", "|" & Name & "|") > 0
End Function

' (the names stay in the order of the alphabet; the name of the object comes first)
Private Sub AddTo(ByRef Names() As String, ByRef Kinds() As Long, ByRef Vals() As String, ByRef N As Long, ByVal Name As String, ByVal Kind As Long, ByVal Values As String)
    Dim k As Long, p As Long
    If N > UBound(Names) Then ReDim Preserve Names(0 To 2 * N): ReDim Preserve Kinds(0 To 2 * N): ReDim Preserve Vals(0 To 2 * N)
    For k = 0 To N - 1
        If StrComp(Names(k), Name, vbTextCompare) > 0 Then Exit For
    Next
    For p = N To k + 1 Step -1
        Names(p) = Names(p - 1): Kinds(p) = Kinds(p - 1): Vals(p) = Vals(p - 1)
    Next
    Names(k) = Name: Kinds(k) = Kind: Vals(k) = Values
    N = N + 1
End Sub

Private Sub PutRow(ByVal Name As String, ByVal Kind As Long, ByVal Values As String, ByVal List As Collection)
    Dim s As String, it As FormItem, isFirst As Boolean, b As Long, ic As String, c As String, info As PropInfo
    If Kind = PK_PLAIN Then
        s = PlainValue(Name)
        If Values <> "" Then b = RB_LIST
    Else
        isFirst = True
        For Each it In List
            c = mDesign.Shown(it, Name)
            If isFirst Then s = c Else If c <> s Then s = ""
            isFirst = False
        Next
        Select Case Kind
        Case PK_FLAG, PK_CHOICE, PK_SOURCE, PK_KEYS: b = RB_LIST
        Case PK_COLOR: b = RB_LIST: If s <> "" Then ic = "=" & ColorNumber(s)
        Case PK_ITEMS, PK_DATA: b = RB_LIST Or RB_FIXED
        Case PK_LINES: b = RB_LIST Or RB_FIXED: s = Replace(s, vbCrLf, " ")
        Case PK_FONT, PK_PICTURE, PK_PAGES, PK_FORMAT: b = RB_DOTS Or RB_FIXED
        Case PK_OTHER: b = RB_FIXED
        Case PK_CUSTOM: b = RB_DOTS Or RB_FIXED: s = ""
        Case PK_TEXT: If Name = "Caption" Or Name = "Text" Then b = RB_LIVE
        End Select
        If b = 0 Or b = RB_LIVE Then If OwnInfo(Name, info) Then b = IIf(info.Page <> "", RB_DOTS, 0)
    End If
    Note Name, Kind, Values
    Rows.AddRow Name & vbTab & Replace(Replace(s, vbTab, " "), vbCrLf, " "), 0, 0, ic, Name, , b
End Sub

Private Function PlainValue(ByVal Key As String) As String
    Dim w() As String, v() As String, k As Long
    w = Split(mPlain, vbCrLf)
    For k = 0 To UBound(w)
        v = Split(w(k) & vbTab, vbTab)
        If v(0) = Key Then PlainValue = v(1): Exit Function
    Next
End Function

Private Function ColorNumber(ByVal Text As String) As Long
    Dim s As String
    s = Text
    If Right$(s, 1) = "&" Then s = Left$(s, Len(s) - 1)
    On Error GoTo None
    ColorNumber = CLng(s)
None:
End Function

' ---------------------------------------------------------------- drawing

Private Function TitleHigh() As Long
    TitleHigh = TextHeight("Ag") + Dp(6)
End Function

Private Function FieldHigh() As Long
    FieldHigh = TextHeight("Ag") + Dp(10)
End Function

Private Function FootHigh() As Long
    If ScaleHeight > Dp(190) Then FootHigh = 3 * TextHeight("Ag") + Dp(8)
End Function

Private Sub Arrange()
    Dim t As Long, h As Long
    t = TitleHigh() + FieldHigh() + TitleHigh()
    h = ScaleHeight - t - FootHigh()
    If h < 1 Then h = 1
    Rows.Move 0, t, ScaleWidth, h
End Sub

' With other colours or another font.
Public Sub Looks()
    Draw
    Rows.Draw
End Sub

Public Sub Draw()
    Dim x As Long, y As Long, k As Long, s As String, it As FormItem, t As Long, f As Long, w() As String, line1 As String, a As Long, info As PropInfo
    t = TitleHigh(): f = FieldHigh()
    Fill 0, 0, ScaleWidth, ScaleHeight, cPaper
    Fill 0, 0, ScaleWidth, t, cHeading
    UserControl.Font.Bold = True
    Write1 Dp(6), Dp(3), "Properties", cInk
    UserControl.Font.Bold = False
    x = ScaleWidth - Dp(16): y = t \ 2
    Line (x, y - Dp(4))-(x + Dp(9), y + Dp(5)), cSoft
    Line (x + Dp(8), y - Dp(4))-(x - 1, y + Dp(5)), cSoft
    ' the object
    Fill 0, t, ScaleWidth, t + f + t, cFace
    Fill Dp(3), t + Dp(2), ScaleWidth - Dp(3), t + f - Dp(1), cPaper
    Line (Dp(3), t + Dp(2))-(ScaleWidth - Dp(4), t + f - Dp(2)), cEdge, B
    If mDesign Is Nothing Then
        s = PlainValue("(Name)"): line1 = PlainValue("")
    ElseIf mDesign.PickedCount < 2 Then
        Set it = mDesign.Lead
        s = it.FullName
        line1 = Mid$(it.Class, InStrRev(it.Class, ".") + 1)
    End If
    x = Dp(9)
    UserControl.Font.Bold = True
    s = Fitting(s, ScaleWidth - Dp(40))
    Write1 x, t + Dp(5), s, cInk
    x = x + TextWidth(s) + Dp(8)
    UserControl.Font.Bold = False
    Write1 x, t + Dp(5), Fitting(line1, ScaleWidth - Dp(26) - x), cInk
    If Not mDesign Is Nothing Then
        x = ScaleWidth - Dp(18): y = t + f \ 2 - Dp(1)
        For k = 0 To Dp(3)
            Fill x + k, y + k, x + 2 * Dp(3) - k + 1, y + k + 1, cInk
        Next
    End If
    ' the two orders
    a = (ScaleWidth - Dp(6)) \ 2
    For k = 0 To 1
        x = Dp(3) + k * a
        If (k = 1) = mGroups Then Fill x, t + f, x + a, t + f + t, cPaper: Fill x, t + f, x + a, t + f + Dp(2), cNavy
        Write1 x + Dp(8), t + f + Dp(3), IIf(k = 0, "Alphabetic", "Categorized"), IIf((k = 1) = mGroups, cInk, cSoft)
    Next
    ' the foot
    f = FootHigh()
    If f = 0 Then Exit Sub
    y = ScaleHeight - f
    Fill 0, y, ScaleWidth, ScaleHeight, cFace
    Fill 0, y, ScaleWidth, y + 1, cEdge
    k = Rows.Chosen
    If k < 0 Or k >= mRowCount Then Exit Sub
    If mRowKind(k) = 0 Then Exit Sub
    UserControl.Font.Bold = True
    Write1 Dp(6), y + Dp(3), mRowName(k), cInk
    UserControl.Font.Bold = False
    If OwnInfo(mRowName(k), info) Then
        s = info.Note
    ElseIf Not mDesign Is Nothing Then
        s = Explained(mDesign.Lead.OwnClass1, mRowName(k))
    Else
        s = Explained("", mRowName(k))
    End If
    w = Split(s, " ")
    y = y + Dp(3) + TextHeight("Ag"): s = "": t = 1
    For k = 0 To UBound(w)
        If TextWidth(s & w(k)) > ScaleWidth - Dp(12) And s <> "" And t = 1 Then
            Write1 Dp(6), y, s, cInk
            y = y + TextHeight("Ag"): s = "": t = 2
        End If
        s = s & w(k) & " "
    Next
    Write1 Dp(6), y, Fitting(RTrim$(s), ScaleWidth - Dp(12)), cInk
End Sub

' ---------------------------------------------------------------- the pane itself

Private Sub UserControl_Resize()
    On Error GoTo Fault
    CloseDrop False
    Arrange
    Draw
    Exit Sub
Fault:
    Oops "UserControl_Resize"
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim t As Long, f As Long
    On Error GoTo Fault
    t = TitleHigh(): f = FieldHigh()
    If mOpen <> DROP_NONE Then CloseDrop True
    If Y < t Then
        If X > ScaleWidth - Dp(20) Then RaiseEvent CloseAsked
    ElseIf Y < t + f Then
        If mClosedRow = -2 And Abs(Timer - mClosedAt) < 0.4 Then mClosedRow = -1 Else OpenObjects
    ElseIf Y < t + f + t Then
        If (X > ScaleWidth \ 2) <> mGroups Then mGroups = Not mGroups: Refresh1
        Rows.SetFocus
    Else
        Rows.SetFocus
    End If
    Exit Sub
Fault:
    Oops "UserControl_MouseDown"
End Sub

Private Sub UserControl_GotFocus()
    On Error GoTo Fault
    Rows.SetFocus
    Exit Sub
Fault:
    Oops "UserControl_GotFocus"
End Sub

' ---------------------------------------------------------------- the rows

Private Sub Rows_RowPicked(ByVal Index As Long)
    On Error GoTo Fault
    mTyping = mTyping + 1
    Draw
    Exit Sub
Fault:
    Oops "Rows_RowPicked"
End Sub

Private Sub Rows_RowToggled(ByVal Index As Long)
    On Error GoTo Fault
    Toggle Index
    Exit Sub
Fault:
    Oops "Rows_RowToggled"
End Sub

Private Sub Toggle(ByVal Index As Long)
    Dim k As String
    k = "|" & mRowName(Index) & "|"
    If InStr(mShut, k) > 0 Then mShut = Replace(mShut, k, "") Else mShut = mShut & k
    Refresh1
End Sub

Private Function MayChange() As Boolean
    Dim no As Boolean
    RaiseEvent BeforeChange(no)
    MayChange = Not no
End Function

' The property of the row gets the value Text.
Private Sub Take1(ByVal Index As Long, ByVal Text As String)
    Dim s As String, n As String
    If mBusy Then Exit Sub
    mBusy = True
    n = mRowName(Index)
    If mRowKind(Index) = PK_PLAIN Then
        RaiseEvent PlainEdited(n, Text)
    ElseIf MayChange() Then
        If n = "(Name)" Then Text = Trim$(Text): If mDesign.Lead Is mDesign.Root Then RaiseEvent FormNaming(Text, s)
        If s = "" Then s = mDesign.SetProp(n, Text)
        If s <> "" Then RaiseEvent Said(s)
    End If
    mBusy = False
    Refresh1
End Sub

Private Sub Rows_RowEdited(ByVal Index As Long, ByVal Text As String)
    On Error GoTo Fault
    Take1 Index, Text
    Exit Sub
Fault:
    mBusy = False
    Oops "Rows_RowEdited"
End Sub

' Letter for letter: the form shows it at once.
Private Sub Rows_RowTyped(ByVal Index As Long, ByVal Text As String)
    On Error GoTo Fault
    If mBusy Then Exit Sub
    mBusy = True
    If Not MayChange() Then
        Refresh1
    Else
        mDesign.SetProp mRowName(Index), Text, "typed " & mTyping & mRowName(Index)
    End If
    mBusy = False
    Exit Sub
Fault:
    mBusy = False
    Oops "Rows_RowTyped"
End Sub

Private Sub Rows_RowCleared(ByVal Index As Long)
    On Error GoTo Fault
    If mRowKind(Index) = PK_PICTURE Then If MayChange() Then mDesign.SetPicture mRowName(Index), "": Refresh1
    Exit Sub
Fault:
    Oops "Rows_RowCleared"
End Sub

' A double click: the next value, or what the button does.
Private Sub Rows_RowOpened(ByVal Index As Long)
    Dim w() As String, k As Long, s As String
    On Error GoTo Fault
    Select Case mRowKind(Index)
    Case 0: Toggle Index
    Case PK_FLAG, PK_CHOICE, PK_SOURCE, PK_KEYS, PK_PLAIN
        w = Split(ValuesFor(Index), "|")
        If UBound(w) < 0 Then Rows.StartEdit Index: Exit Sub
        s = Rows.RowText(Index, 1)
        For k = 0 To UBound(w)
            If w(k) = s Then Exit For
        Next
        k = k + 1
        If k > UBound(w) Then k = 0
        Take1 Index, w(k)
    Case PK_COLOR, PK_LINES, PK_ITEMS, PK_DATA, PK_FONT, PK_PICTURE, PK_PAGES, PK_CUSTOM: OpenFor Index
    Case Else: Rows.StartEdit Index
    End Select
    Exit Sub
Fault:
    mBusy = False
    Oops "Rows_RowOpened"
End Sub

Private Sub Rows_ButtonAsked(ByVal Index As Long)
    On Error GoTo Fault
    If mClosedRow = Index And Abs(Timer - mClosedAt) < 0.4 Then mClosedRow = -1: Exit Sub
    OpenFor Index
    Exit Sub
Fault:
    Oops "Rows_ButtonAsked"
End Sub

' Ctrl+Shift and a letter: the next property that begins with it (VB6).
Private Sub Rows_KeyAsked(KeyCode As Integer, ByVal Shift As Integer)
    On Error GoTo Fault
    If Shift = 3 And KeyCode >= vbKeyA And KeyCode < vbKeyZ Then JumpTo Chr$(KeyCode): KeyCode = 0
    If KeyCode = vbKeyZ And (Shift = 2 Or Shift = 3) Then RaiseEvent UndoAsked(Shift = 3): KeyCode = 0
    Exit Sub
Fault:
    Oops "Rows_KeyAsked"
End Sub

Public Sub JumpTo(ByVal Letter As String)
    Dim k As Long, n As Long
    For n = 1 To mRowCount
        k = (Rows.Chosen + n) Mod mRowCount
        If UCase$(Left$(Replace(mRowName(k), "(", ""), 1)) = Letter And mRowKind(k) <> 0 Then Rows.Chosen = k: Rows_RowPicked k: Exit For
    Next
    Rows.SetFocus
End Sub

' A letter typed on the form goes to the property that was chosen last.
Public Sub TypeLetter(ByVal Letter As String)
    Dim n As Variant
    For Each n In Array("Caption", "Text", "(Name)")
        If Rows.Chosen >= 0 Then Exit For
        Rows.PickKey CStr(n)
    Next
    If Rows.Chosen < 0 Then Exit Sub
    Rows_RowPicked Rows.Chosen
    Rows.StartTyping Letter
End Sub

' ---------------------------------------------------------------- what hangs open below a row

Private Function ValuesFor(ByVal Index As Long) As String
    Dim it As FormItem
    Select Case mRowKind(Index)
    Case PK_FLAG: ValuesFor = "True|False"
    Case PK_KEYS: ValuesFor = AllKeys()
    Case PK_SOURCE
        For Each it In mDesign.Tree.All()
            If LCase$(it.OwnClass1) = "data" Then ValuesFor = ValuesFor & "|" & it.Name
        Next
    Case Else: ValuesFor = mRowValues(Index)
    End Select
End Function

Private Sub OpenFor(ByVal Index As Long)
    Dim w() As String, k As Long, s As String
    If Index < 0 Or Index >= mRowCount Then Exit Sub
    CloseDrop False
    mOpenRow = Index
    Select Case mRowKind(Index)
    Case PK_PAGES: If MayChange() Then RaiseEvent PagesAsked: Refresh1
    Case PK_FORMAT: If MayChange() Then RaiseEvent FormatAsked: Refresh1
    Case PK_CUSTOM: If MayChange() Then RaiseEvent CustomAsked: Refresh1
    Case PK_TEXT, PK_NUMBER, PK_SIZE: If MayChange() Then RaiseEvent CustomAsked: Refresh1     ' (it has a page of its own)
    Case PK_FONT: If MayChange() Then RaiseEvent FontAsked(mRowName(Index)): Refresh1
    Case PK_PICTURE: If MayChange() Then RaiseEvent PictureAsked(mRowName(Index)): Refresh1
    Case PK_FLAG, PK_CHOICE, PK_SOURCE, PK_KEYS, PK_PLAIN
        w = Split(ValuesFor(Index), "|")
        If UBound(w) < 0 Then Exit Sub
        Drop.SetColumns "Value", "100", False
        Drop.BeginRows
        For k = 0 To UBound(w): Drop.AddRow w(k), 0, 0, "", "v" & k: Next
        Drop.EndRows
        PlaceDrop Drop, 0, UBound(w) + 1
        s = Rows.RowText(Index, 1)
        For k = 0 To UBound(w)
            If w(k) = s Then Drop.Chosen = k
        Next
        mOpen = DROP_VALUES
        Drop.SetFocus
    Case PK_LINES, PK_ITEMS, PK_DATA
        Lines1.Font.Name = UiFace: Lines1.Font.Size = UiPoints
        Lines1.BackColor = cPaper: Lines1.ForeColor = cInk
        Lines1.Text = mDesign.LinesOf(mDesign.Lead, mRowName(Index))
        PlaceDrop Lines1, Dp(160), 6
        mOpen = DROP_LINES
        Lines1.SelStart = Len(Lines1.Text)
        Lines1.SetFocus
    Case PK_COLOR
        mOpen = DROP_COLORS
        mSystem = (Left$(Rows.RowText(Index, 1), 4) = "&H80")
        ShowColors
    End Select
End Sub

' Below the row, or above it where there is more room.
Private Sub PlaceDrop(ByVal Box As Object, ByVal Wide As Long, ByVal Lines As Long)
    Dim t As Long, h As Long, x As Long, w As Long, y As Long, room As Long, high As Long
    Rows.RowPlace mOpenRow, t, h
    y = Rows.Top + t + h
    x = Rows.ColumnLeft(1)
    w = ScaleWidth - x
    If w < Wide Then w = Wide
    If w > ScaleWidth Then w = ScaleWidth
    high = Lines * h + 2
    room = ScaleHeight - y
    If high > room And y - h > room Then
        room = y - h
        If high > room Then high = room
        y = y - h - high
    ElseIf high > room Then
        high = room
    End If
    Box.Move ScaleWidth - w, y, w, high
    Box.ZOrder 0
    Box.Visible = True
End Sub

' Take: the lines that were written count.
Private Sub CloseDrop(ByVal Take As Boolean)
    Dim was As Long, s As String
    If mOpen = DROP_NONE Then Exit Sub
    was = mOpen
    mOpen = DROP_NONE
    mClosedRow = IIf(was = DROP_OBJECTS, -2, mOpenRow): mClosedAt = Timer
    Drop.Visible = False: ColorPad.Visible = False
    If was = DROP_LINES Then
        s = Lines1.Text
        Lines1.Visible = False
        If Take And mOpenRow < mRowCount Then If s <> mDesign.LinesOf(mDesign.Lead, mRowName(mOpenRow)) Then Take1 mOpenRow, s
    End If
End Sub

Private Sub OpenObjects()
    Dim it As FormItem, k As Long, c As FormItem, n As Long
    If mDesign Is Nothing Then Exit Sub
    Set mObjects = New Collection
    For Each it In mDesign.Tree.All()
        For k = 1 To mObjects.Count
            Set c = mObjects(k)
            If StrComp(c.Name, it.Name, vbTextCompare) > 0 Or (LCase$(c.Name) = LCase$(it.Name) And c.Num("Index", 0) > it.Num("Index", 0)) Then Exit For
        Next
        If k > mObjects.Count Then mObjects.Add it Else mObjects.Add it, , k
    Next
    Drop.SetColumns "Name|Class", "55|45", False
    Drop.BeginRows
    For Each it In mObjects
        Drop.AddRow it.FullName & vbTab & Mid$(it.Class, InStrRev(it.Class, ".") + 1), 0, 0, "", "o" & k & it.FullName
    Next
    Drop.EndRows
    k = TitleHigh() + FieldHigh() - Dp(1)
    n = Drop.HighFor(mObjects.Count) + 2
    If n > ScaleHeight - k Then n = ScaleHeight - k
    Drop.Move Dp(3), k, ScaleWidth - Dp(6), n
    Drop.ZOrder 0
    Drop.Visible = True
    For k = 1 To mObjects.Count
        If mObjects(k) Is mDesign.Lead Then Drop.Chosen = k - 1
    Next
    mOpen = DROP_OBJECTS
    Drop.SetFocus
End Sub

Private Sub Drop_RowOpened(ByVal Index As Long)
    Dim was As Long, s As String
    On Error GoTo Fault
    was = mOpen
    s = Drop.RowText(Index, 0)
    CloseDrop False
    Rows.SetFocus
    Select Case was
    Case DROP_OBJECTS: mDesign.Pick mObjects(Index + 1): Refresh1
    Case DROP_VALUES: Take1 mOpenRow, s
    Case DROP_COLORS: Take1 mOpenRow, "&H" & Hex$(CLng(&H80000000 + Index)) & "&"
    End Select
    Exit Sub
Fault:
    mBusy = False
    Oops "Drop_RowOpened"
End Sub

Private Sub Drop_KeyAsked(KeyCode As Integer, ByVal Shift As Integer)
    On Error GoTo Fault
    If KeyCode = vbKeyEscape Or (KeyCode = vbKeyUp And Shift = 4) Then KeyCode = 0: CloseDrop False: Rows.SetFocus
    Exit Sub
Fault:
    Oops "Drop_KeyAsked"
End Sub

Private Sub Drop_FocusGone()
    On Error GoTo Fault
    If mOpen = DROP_COLORS Then If UserControl.ActiveControl Is ColorPad Then Exit Sub
    CloseDrop False
    Exit Sub
Fault:
    Oops "Drop_FocusGone"
End Sub

' ---------------------------------------------------------------- lines

Private Sub Lines1_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Fault
    If KeyCode = vbKeyEscape Then
        CloseDrop False: Rows.SetFocus
    ElseIf KeyCode = vbKeyReturn Then
        If (Shift And 2) <> 0 Then Lines1.SelText = vbCrLf Else CloseDrop True: Rows.SetFocus
    Else
        Exit Sub
    End If
    KeyCode = 0
    Exit Sub
Fault:
    Oops "Lines1_KeyDown"
End Sub

Private Sub Lines1_KeyPress(KeyAscii As Integer)
    On Error GoTo Fault
    If KeyAscii = 13 Or KeyAscii = 10 Or KeyAscii = 27 Then KeyAscii = 0
    Exit Sub
Fault:
    Oops "Lines1_KeyPress"
End Sub

Private Sub Lines1_LostFocus()
    On Error GoTo Fault
    CloseDrop True
    Exit Sub
Fault:
    Oops "Lines1_LostFocus"
End Sub

' ---------------------------------------------------------------- colours

' (all numbers of colours have eight digits)
' VB6's 48 colours, row by row.
Private Function PadColor(ByVal Index As Long) As Long
    Const ALL48 As String = "FFFFFFC0C0FFC0E0FFC0FFFFC0FFC0FFFFC0FFC0C0FFC0FFE0E0E08080FF80C0FF80FFFF80FF80FFFF80FF8080FF80FFC0C0C00000FF0080FF00FFFF00FF00FFFF00FF0000FF00FF" & _
        "8080800000C00040C000C0C000C000C0C000C00000C000C0404040000080004080008080008000808000800000800080000000000040404080004040004000404000400000400040"
    PadColor = CLng("&H00" & Mid$(ALL48, Index * 6 + 1, 6))
End Function

' The user's own colours, below VB6's: 16 boxes, white until one is made (a right click). They are kept for all projects.
Private Function OwnColor(ByVal Index As Long) As Long
    OwnColor = Val("&H" & GetSetting("UBE", "Colors", CStr(Index), "FFFFFF") & "&") And &HFFFFFF
End Function

Private Function CellHigh() As Long
    CellHigh = Dp(17)
End Function

Private Sub ShowColors()
    Dim w() As String, k As Long, t As Long, h As Long, s As String
    Rows.RowPlace mOpenRow, t, h
    PlaceDrop ColorPad, 8 * Dp(20) + Dp(6), (TitleHigh() + 8 * CellHigh() + Dp(14)) \ h + 1
    DrawPad
    If Not mSystem Then Drop.Visible = False: ColorPad.SetFocus: Exit Sub
    w = Split(SystemColors(), "|")
    Drop.SetColumns "Color", "100", False
    Drop.BeginRows
    For k = 0 To UBound(w)
        Drop.AddRow w(k), 0, 0, "=" & (&H80000000 + k), "c" & k
    Next
    Drop.EndRows
    t = TitleHigh()
    Drop.Move ColorPad.Left + 1, ColorPad.Top + t, ColorPad.Width - 2, ColorPad.Height - t - 1
    Drop.ZOrder 0
    Drop.Visible = True
    s = Rows.RowText(mOpenRow, 1)
    If Left$(s, 4) = "&H80" Then Drop.Chosen = ColorNumber(s) And &HFF&
    Drop.SetFocus
End Sub

Private Sub DrawPad()
    Dim k As Long, x As Long, y As Long, a As Long, now1 As Long, isIt As Boolean, c As Long
    ColorPad.Font.Name = UiFace: ColorPad.Font.Size = UiPoints
    ColorPad.BackColor = cPaper
    ColorPad.Line (0, 0)-(ColorPad.ScaleWidth, TitleHigh()), cFace, BF
    a = ColorPad.ScaleWidth \ 2
    k = IIf(mSystem, 1, 0)
    ColorPad.Line (k * a, 0)-(k * a + a, TitleHigh()), cPaper, BF
    ColorPad.Line (k * a, 0)-(k * a + a, Dp(1)), cNavy, BF
    For k = 0 To 1
        ColorPad.CurrentX = k * a + Dp(8): ColorPad.CurrentY = Dp(3)
        ColorPad.ForeColor = IIf((k = 1) = mSystem, cInk, cSoft)
        ColorPad.Print IIf(k = 0, "Palette", "System");
    Next
    If mSystem Then Exit Sub
    isIt = Rows.RowText(mOpenRow, 1) <> "": now1 = ColorNumber(Rows.RowText(mOpenRow, 1))
    a = (ColorPad.ScaleWidth - Dp(4)) \ 8
    For k = 0 To 63
        If k < 48 Then c = PadColor(k) Else c = OwnColor(k - 48)
        x = Dp(2) + (k Mod 8) * a: y = TitleHigh() + Dp(3) + (k \ 8) * CellHigh() + IIf(k > 47, Dp(6), 0)
        If isIt And c = now1 Then ColorPad.Line (x, y)-(x + a - 1, y + CellHigh() - 1), cInk, B: isIt = False
        ColorPad.Line (x + Dp(2), y + Dp(2))-(x + a - Dp(3), y + CellHigh() - Dp(3)), c, BF
        ColorPad.Line (x + Dp(2), y + Dp(2))-(x + a - Dp(3), y + CellHigh() - Dp(3)), cSoft, B
    Next
End Sub

Private Sub ColorPad_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim c As Long, r As Long, row As Long, own As Long
    On Error GoTo Fault
    If mOpen <> DROP_COLORS Then Exit Sub
    If Y < TitleHigh() Then
        If (X > ColorPad.ScaleWidth \ 2) <> mSystem Then mSystem = Not mSystem
        ShowColors
        Exit Sub
    End If
    If mSystem Then Exit Sub
    c = (X - Dp(2)) \ ((ColorPad.ScaleWidth - Dp(4)) \ 8): r = Y - TitleHigh() - Dp(3)
    If r >= 6 * CellHigh() Then r = r - Dp(6): If r < 6 * CellHigh() Then Exit Sub
    If r < 0 Then Exit Sub
    r = r \ CellHigh()
    If c < 0 Or c > 7 Or r > 7 Then Exit Sub
    row = mOpenRow
    own = r * 8 + c - 48
    If own < 0 Then c = PadColor(own + 48) Else c = OwnColor(own)
    If Button = 2 And own < 0 Then Exit Sub
    CloseDrop False
    Rows.SetFocus
    If Button = 2 Then
        If Not ColorBox.Ask(c) Then Unload ColorBox: Exit Sub
        Unload ColorBox
        SaveSetting "UBE", "Colors", CStr(own), Right$("00000" & Hex$(c), 6)
    End If
    Take1 row, "&H" & Right$("0000000" & Hex$(c), 8) & "&"
    Exit Sub
Fault:
    mBusy = False
    Oops "ColorPad_MouseDown"
End Sub

Private Sub ColorPad_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Fault
    If KeyCode = vbKeyEscape Then KeyCode = 0: CloseDrop False: Rows.SetFocus
    Exit Sub
Fault:
    Oops "ColorPad_KeyDown"
End Sub

Private Sub ColorPad_LostFocus()
    On Error GoTo Fault
    If mOpen = DROP_COLORS And mSystem Then If UserControl.ActiveControl Is Drop Or UserControl.ActiveControl Is ColorPad Then Exit Sub
    CloseDrop False
    Exit Sub
Fault:
    Oops "ColorPad_LostFocus"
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
