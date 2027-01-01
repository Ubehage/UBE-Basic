VERSION 5.00
Begin VB.UserControl FormBox 
   ClientHeight    =   4500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   KeyPreview      =   -1  'True
   MousePointer    =   1  'Arrow
   ScaleHeight     =   300
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   400
   Begin VB.PictureBox MenuPad 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   600
      Index           =   0
      Left            =   1500
      ScaleHeight     =   40
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   100
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   600
      Visible         =   0   'False
      Width           =   1500
   End
   Begin VB.PictureBox BarSide 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1500
      Index           =   1
      Left            =   5700
      ScaleHeight     =   100
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   12
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   180
   End
   Begin VB.PictureBox BarSide 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   180
      Index           =   0
      Left            =   0
      ScaleHeight     =   12
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   100
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4200
      Visible         =   0   'False
      Width           =   1500
   End
   Begin VB.PictureBox Grip 
      BorderStyle     =   0  'None
      Height          =   90
      Index           =   0
      Left            =   0
      ScaleHeight     =   6
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   6
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.PictureBox Edge 
      BorderStyle     =   0  'None
      Height          =   15
      Index           =   0
      Left            =   0
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   90
   End
   Begin VB.PictureBox TabMark 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   270
      Index           =   0
      Left            =   0
      ScaleMode       =   3  'Pixel
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   330
   End
   Begin VB.PictureBox Port 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Enabled         =   0   'False
      Height          =   3000
      Left            =   180
      ScaleHeight     =   200
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   300
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   180
      Width           =   4500
      Begin VB.PictureBox Sheet 
         AutoRedraw      =   -1  'True
         BorderStyle     =   0  'None
         Height          =   2400
         Left            =   0
         ScaleHeight     =   2400
         ScaleWidth      =   3600
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   450
         Width           =   3600
      End
   End
   Begin VB.TextBox TextBars0 
      Height          =   495
      Index           =   0
      Left            =   0
      MultiLine       =   -1  'True
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TextBars1 
      Height          =   495
      Index           =   0
      Left            =   0
      MultiLine       =   -1  'True
      ScrollBars      =   1  'Horizontal
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TextBars2 
      Height          =   495
      Index           =   0
      Left            =   0
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox TextBars3 
      Height          =   495
      Index           =   0
      Left            =   0
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ListBox ListFree 
      Height          =   450
      Index           =   0
      IntegralHeight  =   0   'False
      Left            =   0
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ListBox ListChecks 
      Height          =   450
      Index           =   0
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ListBox ListChecksFree 
      Height          =   450
      Index           =   0
      IntegralHeight  =   0   'False
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ComboBox ComboSimple 
      Height          =   1050
      Index           =   0
      Left            =   0
      Style           =   1  'Simple Combo
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ComboBox ComboSimpleFree 
      Height          =   1050
      Index           =   0
      IntegralHeight  =   0   'False
      Left            =   0
      Style           =   1  'Simple Combo
      TabIndex        =   28
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.ComboBox ComboDrop 
      Height          =   315
      Index           =   0
      Left            =   0
      Style           =   2  'Dropdown List
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
End
Attribute VB_Name = "FormBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Shows a form that is being designed (Designer) with real controls, and lets the mouse and the keys change it. The controls stand in Port, that is not
' enabled: they look as always, but what the mouse does over them comes here (ide/DESIGN.md "What is seen").
Option Explicit

Public Event Entered()                                          ' it has the keyboard now
Public Event BeforeChange(ByRef Cancel As Boolean)              ' the user begins to change something
Public Event Opened(ByVal It As FormItem)                       ' a double click: its code is wanted
Public Event MenuAsked()
Public Event ControlNew(ByVal Class As String)                  ' just before one is added
Public Event ToolDone()                                         ' the tool of the toolbox was used
Public Event Noted(ByVal Text As String)                        ' place and size
Public Event Said(ByVal Text As String)
Public Event KeyAsked(ByRef KeyCode As Integer, ByVal Shift As Integer)
Public Event SheetAsked(ByVal Class As String)                  ' the own properties of a library's or the project's control are wanted (ControlBook.PutSheet)
Public Event LiveChanged(ByVal It As FormItem)                  ' a live control has told its values
Public Event LetterAsked(ByVal Letter As String)                ' typed on the form: for the Properties window

Public ShowsGrid As Boolean
Private mClassic As Boolean                                     ' the program of the form has the looks of old Windows (VisualStyles=0)

Private WithEvents mDesign As Designer
Private WithEvents mDesk As LiveDesk       ' where the controls live that are not VB's own; Nothing: they are shown as boxes

' what is shown now
Private mItem() As FormItem, mSign() As String, mSpot() As String, mLive() As Object, mOf() As Long, mOwn() As LiveItem, mCount As Long
Private mNext As Long                      ' numbers for the names of the live controls
Private mPictures As Collection            ' by the value that names the piece
Private mBase As String                    ' the lines of the form that the background was drawn for

Private mDot As Double                     ' twips of a dot of the screen
Private mLookX As Long, mLookY As Long     ' how far it is scrolled
Private mBars(0 To 1) As BarPart

' the mouse
' The form's title and menus are drawn in the system's own colours: they show what the program will show, not how the IDE looks.
Private Const MENU_FACE As Long = &H80000004, MENU_INK As Long = &H80000007, MENU_SOFT As Long = &H80000011, MENU_EDGE As Long = &H80000010
Private Const M_NONE As Long = 0, M_PRESS As Long = 1, M_MOVE As Long = 2, M_SIZE As Long = 3, M_RUBBER As Long = 4, M_DRAW As Long = 5
Private mMode As Long
Private mX As Double, mY As Double         ' where it went down, in dots
Private mBox As FormItem                   ' what is drawn on
Private mHit As FormItem
Private mSide As Long                      ' of a handle: 0 to 7 from the upper left corner to the right and around; of a line 8 and 9 for its ends
Private mWhat As FormItem                  ' what is sized
Private mShift As Long
Private mAtX As Double, mAtY As Double, mAtW As Double, mAtH As Double     ' the place that it has at the moment, in twips
Private mFromX As Double, mFromY As Double, mFromW As Double, mFromH As Double
Private mGripItem() As FormItem, mGripSide() As Long, mGrips As Long, mGripsMade As Long, mEdgesMade As Long
Private mTool As String, mKeepTool As Boolean
' The tab order view: the numbers on the controls; a click gives the next one
Private mTabs As Boolean, mTabNext As Long, mGiven() As String, mMarkOf() As FormItem, mMarks As Long, mMarksMade As Long
' The menus that are open: one pad for each submenu
Private mPadOf() As FormItem, mPadHot() As Long, mPads As Long, mPadsMade As Long

Private Sub UserControl_Initialize()
    Set mBars(0) = New BarPart: Set mBars(1) = New BarPart
    ReDim mItem(0 To 31): ReDim mSign(0 To 31): ReDim mSpot(0 To 31): ReDim mLive(0 To 31): ReDim mOf(0 To 31): ReDim mOwn(0 To 31)
    ReDim mGripItem(0 To 7): ReDim mGripSide(0 To 7)
    Set mPictures = New Collection
    ShowsGrid = True
    mDot = Screen.TwipsPerPixelX
    If mDot <= 0 Then mDot = 15
End Sub

Public Property Get Design() As Designer
    Set Design = mDesign
End Property

Public Property Set Design(ByVal NewDesign As Designer)
    If mDesign Is NewDesign Then Exit Property
    mMode = M_NONE
    mTabs = False
    ClearAll
    Set mDesign = NewDesign
    Set mPictures = New Collection
    mLookX = 0: mLookY = 0
    mBase = ""
    If Not mDesign Is Nothing Then Rebuild
    Port.Visible = Not mDesign Is Nothing
    Looks
    ShowGrips
End Property

' Before Design is set.
Public Property Let Classic(ByVal Yes As Boolean)
    If mClassic = Yes Then Exit Property
    Set Design = Nothing
    mClassic = Yes
End Property

' Before Design is set.
Public Property Set Desk(ByVal NewDesk As LiveDesk)
    If mDesk Is NewDesk Then Exit Property
    Set Design = Nothing
    Set mDesk = NewDesk
End Property

' "": the pointer. Class: what is drawn next. Keep: it stays chosen.
Public Sub UseTool(ByVal Class As String, ByVal Keep As Boolean)
    mTool = Class: mKeepTool = Keep
    If Class <> "" And mTabs Then mTabs = False: ShowGrips
    MousePointer = IIf(Class = "", vbArrow, vbCrosshair)
End Sub

' After another theme or other options.
Public Sub Looks()
    BackColor = cEdge
    mBase = ""
    If Not mDesign Is Nothing Then DrawBack
    PutPort
    DrawBars
End Sub

' ---------------------------------------------------------------- the frame, the menu bar and the grid

Private Function IsWindow() As Boolean
    Dim c As String
    c = LCase$(mDesign.Root.OwnClass1)
    IsWindow = (c = "form" Or c = "mdiform")
End Function

Private Function TitleHigh() As Long
    If IsWindow() Then If mDesign.Root.Num("BorderStyle", 2) <> 0 Then TitleHigh = Dp(IIf(mDesign.Root.Num("BorderStyle", 2) > 3, 24, 30))
End Function

Private Function MenuNames() As String
    Dim c As FormItem
    For Each c In mDesign.Root.Kids
        If mDesign.Tree.LayerOf(c) = 2 And c.Num("Visible", -1) <> 0 Then MenuNames = MenuNames & Replace(Replace(Replace(mDesign.Shown(c, "Caption"), "&&", vbNullChar), "&", ""), vbNullChar, "&") & vbLf
    Next
End Function

Private Function MenuHigh() As Long
    If MenuNames() <> "" Then MenuHigh = Dp(20)
End Function

' The inside of the form, in dots.
Private Sub SheetSize(ByRef W As Long, ByRef H As Long)
    Dim a As Double, b As Double
    mDesign.InnerSize mDesign.Root, a, b
    W = CLng(a / mDot): H = CLng(b / mDot)
End Sub

Private Function BaseLines() As String
    Dim k As Long, r As FormItem
    Set r = mDesign.Root
    For k = 0 To r.Count - 1
        If InStr("|backcolor|picture|clientwidth|clientheight|caption|borderstyle|icon|controlbox|minbutton|maxbutton|", "|" & r.Key(k) & "|") > 0 Then BaseLines = BaseLines & r.Raw(k)
    Next
    BaseLines = BaseLines & MenuNames() & "|" & ShowsGrid & "|" & mDesign.GridX & "|" & mDesign.GridY & "|" & IsDark
End Function

Private Sub DrawBack()
    Dim w As Long, h As Long, t As Long, m As Long, s As String
    s = BaseLines()
    If s = mBase Then Exit Sub
    mBase = s
    SheetSize w, h
    SizeBack w, h
    t = TitleHigh(): m = MenuHigh()
    DrawTitle w + 2, t
    DrawMenus w, t, m
    With Sheet
        .BackColor = mDesign.Root.Num("BackColor", IIf(LCase$(mDesign.Root.OwnClass1) = "mdiform", &H8000000C, &H8000000F))
        Set .Picture = PictureOf(mDesign.Root, "Picture")
    End With
    DrawGrid Sheet, w, h
End Sub

Private Sub SizeBack(ByVal W As Long, ByVal H As Long)
    Dim t As Long
    t = 1 + TitleHigh() + MenuHigh()
    Port.Move 0, 0, W + 2, H + t + 1
    Sheet.Move 1, t, IIf(W < 1, 1, W), IIf(H < 1, 1, H)
End Sub

Private Sub DrawGrid(ByVal Box As Object, ByVal W As Long, ByVal H As Long)
    Dim x As Double, y As Double, c As Long
    If mDesign.Root Is Nothing Then Exit Sub
    Box.Cls
    If Not ShowsGrid Or mDesign.GridX < 45 Or mDesign.GridY < 45 Then Exit Sub
    c = &H80000012
    For x = 0 To W * mDot Step mDesign.GridX
        For y = 0 To H * mDot Step mDesign.GridY
            Box.PSet (x, y), c
        Next
    Next
End Sub

Private Sub DrawTitle(ByVal W As Long, ByVal T As Long)
    Dim x As Long, y As Long, s As String, r As FormItem, n As Long, small As Boolean, ink As Long, ic As Object
    Set r = mDesign.Root
    Port.BackColor = cEdge
    Port.Cls
    Port.Line (0, 0)-(Port.ScaleWidth - 1, Port.ScaleHeight - 1), cSoft, B
    If T = 0 Then Exit Sub
    small = r.Num("BorderStyle", 2) > 3
    ink = MENU_INK
    Port.Line (1, 1)-(W - 2, T), MENU_FACE, BF
    Port.Font.Name = UiFace: Port.Font.Size = UiPoints
    x = Dp(8)
    If r.Num("ControlBox", -1) <> 0 And Not small And r.Num("BorderStyle", 2) <> 3 Then
        Set ic = PictureOf(r, "Icon")
        If ic Is Nothing Then Set ic = MainWindow.Icon
        On Error Resume Next
        Port.PaintPicture ic, x, (T - Dp(16)) \ 2 + 1, Dp(16), Dp(16)
        On Error GoTo 0
        x = x + Dp(22)
    End If
    If r.Num("ControlBox", -1) <> 0 Then
        y = T \ 2 + 1
        n = W - Dp(18)
        Port.Line (n - Dp(5), y - Dp(5))-(n + Dp(5) + 1, y + Dp(5) + 1), ink: Port.Line (n + Dp(5), y - Dp(5))-(n - Dp(5) - 1, y + Dp(5) + 1), ink
        If r.Num("BorderStyle", 2) <= 2 And (r.Num("MaxButton", -1) <> 0 Or r.Num("MinButton", -1) <> 0) Then
            n = n - Dp(34)
            Port.Line (n - Dp(5), y - Dp(5))-(n + Dp(5), y + Dp(5)), IIf(r.Num("MaxButton", -1) <> 0, ink, MENU_SOFT), B
            n = n - Dp(34)
            Port.Line (n - Dp(5), y)-(n + Dp(5) + 1, y), IIf(r.Num("MinButton", -1) <> 0, ink, MENU_SOFT)
        End If
        n = n - Dp(12)
    Else
        n = W - Dp(8)
    End If
    s = mDesign.Shown(r, "Caption")
    Do While Len(s) > 0
        If Port.TextWidth(s) <= n - x Then Exit Do
        s = Left$(s, Len(s) - 1)
    Loop
    Port.CurrentX = x: Port.CurrentY = (T - Port.TextHeight("A")) \ 2 + 1
    Port.ForeColor = ink
    Port.Print s
End Sub

Private Sub DrawMenus(ByVal W As Long, ByVal T As Long, ByVal M As Long)
    Dim k As Long, names() As String, x As Long
    If M = 0 Then Exit Sub
    Port.Line (1, T + 1)-(W, T + M), MENU_FACE, BF
    names = Split(MenuNames(), vbLf)
    x = Dp(8)
    Port.ForeColor = MENU_INK
    For k = 0 To UBound(names) - 1
        Port.CurrentX = x: Port.CurrentY = T + 1 + (M - Port.TextHeight("A")) \ 2
        Port.Print names(k)
        x = x + Port.TextWidth(names(k)) + Dp(14)
    Next
End Sub

' Port at its place in what is seen, and the bars.
Private Sub PutPort()
    Dim w As Long, h As Long, k As Long, big As Long
    If mDesign Is Nothing Then BarSide(0).Visible = False: BarSide(1).Visible = False: Exit Sub
    big = Dp(12)
    w = ScaleWidth: h = ScaleHeight
    For k = 0 To 1
        mBars(0).Total = Port.Width + Dp(32): mBars(1).Total = Port.Height + Dp(32)
        mBars(0).Page = w - IIf(mBars(1).Total > h, big, 0): mBars(1).Page = h - IIf(mBars(0).Total > w, big, 0)
    Next
    mBars(0).Length = mBars(0).Page: mBars(1).Length = mBars(1).Page
    mBars(0).Value = mLookX: mBars(1).Value = mLookY
    mLookX = IIf(mBars(0).Needed, mBars(0).Value, 0): mLookY = IIf(mBars(1).Needed, mBars(1).Value, 0)
    Port.Move Dp(12) - mLookX, Dp(12) - mLookY
    BarSide(0).Visible = mBars(0).Needed
    BarSide(1).Visible = mBars(1).Needed
    If mBars(0).Needed Then BarSide(0).Move 0, h - big, mBars(0).Length, big
    If mBars(1).Needed Then BarSide(1).Move w - big, 0, big, mBars(1).Length
    DrawBars
    TellSeen
End Sub

Private Sub DrawBars()
    Dim c As Long
    If mDesign Is Nothing Then Exit Sub
    c = IIf(mBars(0).Dragged, cSoft, cThumb)
    BarSide(0).BackColor = cFace: BarSide(0).Cls
    If mBars(0).Needed Then BarSide(0).Line (mBars(0).ThumbAt, Dp(3))-(mBars(0).ThumbAt + mBars(0).ThumbSize - 1, Dp(9)), c, BF
    c = IIf(mBars(1).Dragged, cSoft, cThumb)
    BarSide(1).BackColor = cFace: BarSide(1).Cls
    If mBars(1).Needed Then BarSide(1).Line (Dp(3), mBars(1).ThumbAt)-(Dp(9), mBars(1).ThumbAt + mBars(1).ThumbSize - 1), c, BF
End Sub

Private Sub BarSide_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    mBars(Index).Press IIf(Index = 0, X, Y)
    LookAt
    Exit Sub
Fault:
    Oops "BarSide_MouseDown"
End Sub

Private Sub BarSide_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If Not mBars(Index).Dragged Then Exit Sub
    mBars(Index).Drag IIf(Index = 0, X, Y)
    LookAt
    Exit Sub
Fault:
    Oops "BarSide_MouseMove"
End Sub

Private Sub BarSide_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    mBars(Index).Dragged = False
    DrawBars
    Exit Sub
Fault:
    Oops "BarSide_MouseUp"
End Sub

Private Sub LookAt()
    mLookX = mBars(0).Value: mLookY = mBars(1).Value
    PutPort
    ShowGrips
End Sub

Private Sub UserControl_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    If mDesign Is Nothing Or mMode <> M_NONE Then Exit Sub
    If Shift = 1 Or Not mBars(1).Needed Then mBars(0).Value = mLookX - Delta * Dp(48) Else mBars(1).Value = mLookY - Delta * Dp(48)
    LookAt
    Exit Sub
Fault:
    Oops "UserControl_MouseWheel"
End Sub

Private Sub UserControl_Resize()
    On Error GoTo Fault
    PutPort
    ShowGrips
    Exit Sub
Fault:
    Oops "UserControl_Resize"
End Sub

' ---------------------------------------------------------------- the live controls

Private Sub ClearAll()
    Dim k As Long
    For k = mCount - 1 To 0 Step -1
        DropLive k
    Next
    mCount = 0
End Sub

Private Sub DropLive(ByVal K As Long)
    Dim c As Object, n As String
    If mLive(K) Is Nothing Then Exit Sub
    If Not mOwn(K) Is Nothing Then
        If mOwn(K).Id > 0 And Not mDesk Is Nothing Then mDesk.Drop mOwn(K).Id
        Set mOwn(K) = Nothing
    End If
    Set c = mLive(K)
    Set mLive(K) = Nothing
    n = c.Name
    If Left$(n, 5) = "Live_" Then UserControl.Controls.Remove n Else Unload c
End Sub

' The lines of a control that its looks depend on.
Private Function SignOf(ByVal It As FormItem) As String
    Dim k As Long
    If It.OwnClass1 = "" Then
        SignOf = It.Class & "|" & It.FullName & vbLf
        For k = 0 To It.Count - 1
            If It.IsOwnLine(k) Then SignOf = SignOf & It.Raw(k) & LostSign(It, k)
        Next
        Exit Function
    End If
    SignOf = It.Class & "|" & IIf(It.Has("List") Or It.Has("Text"), "", It.Name) & vbLf
    For k = 0 To It.Count - 1
        If Shows(It.Key(k)) Then SignOf = SignOf & It.Raw(k) & LostSign(It, k)
    Next
End Function

' A piece of the .frx that is lost: when it comes back, the line is the same and the control must be made anew.
Private Function LostSign(ByVal It As FormItem, ByVal K As Long) As String
    If mDesign.Bin.Lacks(It.Value(It.Key(K))) Then LostSign = "(lost)"
End Function

' A property that can be seen, and that a control takes while the program runs. (What it does not take comes from the arrays of this control.)
Private Function Shows(ByVal Key As String) As Boolean
    Shows = InStr("|appearance|backcolor|forecolor|backstyle|borderstyle|bordercolor|borderwidth|caption|alignment|enabled|text|value|max|min|largechange|smallchange|fillcolor|fillstyle|drawmode|" & _
        "shape|picture|disabledpicture|maskcolor|usemaskcolor|style|stretch|autosize|wordwrap|usemnemonic|righttoleft|passwordchar|list|columns|font|pattern|archive|hidden|normal|readonly|system|" & _
        "multiline|scrollbars|integralheight|scalemode|", "|" & Key & "|") > 0
End Function

Private Function SpotOf(ByVal It As FormItem) As String
    Dim x As Double, y As Double, w As Double, h As Double
    If LCase$(It.OwnClass1) = "line" Then mDesign.GetEnds It, x, y, w, h Else mDesign.GetPlace It, x, y, w, h
    SpotOf = x & "|" & y & "|" & w & "|" & h
End Function

' Makes what is shown the same as the tree: only the controls that differ are made anew.
Private Sub Rebuild()
    Dim list As Collection, it As FormItem, n As Long, k As Long, j As Long, items() As FormItem, signs() As String, spots() As String, lives() As Object, ofs() As Long, was() As Long, taken() As Boolean, made() As Boolean
    Dim oldNames As Collection, isMoved As Boolean, owns() As LiveItem
    DrawBack
    Set list = New Collection
    For Each it In mDesign.Tree.All()
        If Not it Is mDesign.Root Then If mDesign.Tree.LayerOf(it) < 2 Then list.Add it
    Next
    n = list.Count
    ReDim items(0 To n): ReDim signs(0 To n): ReDim spots(0 To n): ReDim lives(0 To n): ReDim ofs(0 To n): ReDim was(0 To n): ReDim made(0 To n): ReDim owns(0 To n)
    ReDim taken(0 To mCount)
    ' what was shown under the same name
    Set oldNames = New Collection
    For k = 0 To mCount - 1
        If Not HasKey(oldNames, LCase$(mItem(k).FullName)) Then oldNames.Add k, LCase$(mItem(k).FullName)
    Next
    k = 0
    For Each it In list
        Set items(k) = it
        signs(k) = SignOf(it): spots(k) = SpotOf(it)
        ofs(k) = -1
        For j = 0 To k - 1
            If items(j) Is it.Parent Then ofs(k) = j: Exit For
        Next
        was(k) = -1
        If HasKey(oldNames, LCase$(it.FullName)) Then
            j = oldNames(LCase$(it.FullName))
            If mSign(j) = signs(k) Then
                ' (on the same box, and that one stays too)
                If ofs(k) = -1 Then
                    If mOf(j) = -1 Then was(k) = j
                ElseIf mOf(j) >= 0 And was(ofs(k)) >= 0 Then
                    If was(ofs(k)) = mOf(j) Then was(k) = j
                End If
            End If
        End If
        If was(k) >= 0 Then taken(was(k)) = True
        k = k + 1
    Next
    ' (what stands on a box goes before the box)
    For k = mCount - 1 To 0 Step -1
        If Not taken(k) Then DropLive k
    Next
    For k = 0 To n - 1
        If was(k) >= 0 Then
            Set lives(k) = mLive(was(k))
            Set owns(k) = mOwn(was(k))
            If items(k).Live Is Nothing Then Set items(k).Live = mItem(was(k)).Live
            If mSpot(was(k)) <> spots(k) Then PutAt lives(k), items(k): made(k) = True
        Else
            made(k) = True
            If ofs(k) = -1 Then Set lives(k) = MakeLive(items(k), Sheet) Else Set lives(k) = MakeLive(items(k), lives(ofs(k)))
            If items(k).OwnClass1 = "" Then
                Set owns(k) = New LiveItem
                owns(k).IsFresh = (items(k) Is mDesign.Newest)
            End If
        End If
    Next
    ' in front or behind
    isMoved = (n <> mCount)
    For k = 0 To n - 1
        If was(k) <> k Then isMoved = True
    Next
    If isMoved Then
        For k = n - 1 To 0 Step -1
            lives(k).ZOrder 0
        Next
    End If
    If n > UBound(mItem) Then ReDim mItem(0 To n * 2): ReDim mSign(0 To n * 2): ReDim mSpot(0 To n * 2): ReDim mLive(0 To n * 2): ReDim mOf(0 To n * 2): ReDim mOwn(0 To n * 2)
    For k = 0 To n - 1
        Set mItem(k) = items(k): mSign(k) = signs(k): mSpot(k) = spots(k): Set mLive(k) = lives(k): mOf(k) = ofs(k): Set mOwn(k) = owns(k)
    Next
    ' (what is left beyond them is held by nobody)
    For k = n To mCount - 1
        Set mItem(k) = Nothing: Set mLive(k) = Nothing: Set mOwn(k) = Nothing
    Next
    mCount = n
    TellLive
    If mDesign.MayFit Then
        For k = 0 To n - 1
            If made(k) Then FitOne k
        Next
    End If
End Sub

Private Function HasKey(ByVal List As Collection, ByVal Key As String) As Boolean
    Dim v As Variant
    On Error GoTo None
    v = List(Key)
    HasKey = True
None:
End Function

' A control that chooses its size itself says which one it took.
Private Sub FitOne(ByVal K As Long)
    Dim it As FormItem, isIt As Boolean, w As Double, h As Double, x As Double, y As Double, cw As Double, ch As Double
    Set it = mItem(K)
    Select Case LCase$(it.OwnClass1)
    Case "combobox", "drivelistbox", "dirlistbox", "filelistbox": isIt = True
    Case "listbox": isIt = it.Num("IntegralHeight", -1) <> 0
    Case "label", "picturebox": isIt = it.Num("AutoSize", 0) <> 0
    Case "image": isIt = it.Num("Stretch", 0) = 0 And it.Has("Picture")
    End Select
    If Not isIt Then Exit Sub
    On Error GoTo Done
    w = mLive(K).Width: h = mLive(K).Height
    mDesign.GetPlace it, x, y, cw, ch
    If Not (LCase$(it.OwnClass1) = "label" Or LCase$(it.OwnClass1) = "picturebox" Or LCase$(it.OwnClass1) = "image") Then w = cw
    mDesign.Fit it, w, h
    mSpot(K) = SpotOf(it): mSign(K) = SignOf(it)
Done:
End Sub

Private Sub PutAt(ByVal Live As Object, ByVal It As FormItem)
    Dim x As Double, y As Double, w As Double, h As Double
    If LCase$(It.OwnClass1) = "line" Then mDesign.GetEnds It, x, y, w, h Else mDesign.GetPlace It, x, y, w, h
    PutLive Live, It, x, y, w, h
End Sub

' In twips; for a line its ends.
Private Sub PutLive(ByVal Live As Object, ByVal It As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    On Error Resume Next
    If LCase$(It.OwnClass1) = "line" Then
        Live.X1 = X: Live.Y1 = Y: Live.X2 = W: Live.Y2 = H
    ElseIf mDesign.HasOwnHeight(It) Then
        Live.Move X, Y, W
    Else
        Live.Move X, Y, W, H
    End If
End Sub

Private Function LoadOne(ByVal Items As Object, ByVal Box As Object) As Object
    mNext = mNext + 1
    Load Items(mNext)
    Set LoadOne = Items(mNext)
    Set LoadOne.Container = Box
End Function

Private Function AddOne(ByVal Class As String, ByVal Box As Object) As Object
    mNext = mNext + 1
    Set AddOne = UserControl.Controls.Add("VB." & Class, "Live_" & mNext, Box)
End Function

Private Function MakeLive(ByVal It As FormItem, ByVal Box As Object) As Object
    Dim c As Object, cls As String, isWhole As Boolean, isBoxed As Boolean
    On Error GoTo Plain
    cls = LCase$(It.OwnClass1)
    isWhole = It.Num("IntegralHeight", -1) <> 0
    Select Case cls
    Case "", "ole", "timer": isBoxed = True
    Case "textbox"
        If It.Num("MultiLine", 0) <> 0 Then
            Select Case It.Num("ScrollBars", 0)
            Case 1: Set c = LoadOne(TextBars1, Box)
            Case 2: Set c = LoadOne(TextBars2, Box)
            Case 3: Set c = LoadOne(TextBars3, Box)
            Case Else: Set c = LoadOne(TextBars0, Box)
            End Select
        End If
    Case "listbox"
        If It.Num("Style", 0) = 1 Then
            If isWhole Then Set c = LoadOne(ListChecks, Box) Else Set c = LoadOne(ListChecksFree, Box)
        ElseIf Not isWhole Then
            Set c = LoadOne(ListFree, Box)
        End If
    Case "combobox"
        If It.Num("Style", 0) = 1 Then
            If isWhole Then Set c = LoadOne(ComboSimple, Box) Else Set c = LoadOne(ComboSimpleFree, Box)
        ElseIf It.Num("Style", 0) = 2 Then
            Set c = LoadOne(ComboDrop, Box)
        End If
    End Select
    If isBoxed Then GoTo Plain
    If cls = "image" And Not It.Has("Picture") And It.Num("BorderStyle", 0) = 0 Then
        ' (nothing to be seen of it: VB6 shows a line of dashes around it)
        Set c = AddOne("Shape", Box)
        c.BorderStyle = 2
        PutAt c, It
        c.Visible = True
        Set MakeLive = c
        Exit Function
    End If
    If c Is Nothing Then Set c = AddOne(It.OwnClass1, Box)
    On Error Resume Next
    c.TabStop = False
    If mClassic Then MakeClassic c.hWnd
    ApplyLines c, It, cls
    PutAt c, It
    c.Visible = True
    Set MakeLive = c
    Exit Function
Plain:
    On Error GoTo 0
    Set c = AddOne("PictureBox", Box)
    c.TabStop = False
    c.Appearance = 0: c.BorderStyle = 0
    c.AutoRedraw = True
    c.ScaleMode = 3
    PutAt c, It
    If cls = "timer" Then DrawClock c Else DrawNamed c, It
    c.Visible = True
    Set MakeLive = c
End Function

Private Sub DrawClock(ByVal C As Object)
    Dim m As Long
    m = C.ScaleWidth \ 2
    C.BackColor = &H8000000F
    C.Line (0, 0)-(C.ScaleWidth - 1, C.ScaleHeight - 1), &H80000010, B
    C.FillStyle = 0: C.FillColor = vbWhite
    C.Circle (m, m), m * 0.65, RGB(44, 92, 160)
    C.FillStyle = 1
    C.Line (m, m)-(m, m * 0.5), RGB(170, 36, 36): C.Line (m, m)-(m * 1.4, m), RGB(170, 36, 36)
End Sub

Private Sub DrawNamed(ByVal C As Object, ByVal It As FormItem)
    Dim s As String
    C.BackColor = &H8000000F
    C.Line (0, 0)-(C.ScaleWidth - 1, C.ScaleHeight - 1), &H80000010, B
    C.Line (0, 0)-(C.ScaleWidth, C.ScaleHeight), &H80000014
    C.Line (0, C.ScaleHeight)-(C.ScaleWidth, 0), &H80000014
    C.ForeColor = &H80000012
    s = It.Name
    C.CurrentX = (C.ScaleWidth - C.TextWidth(s)) \ 2: C.CurrentY = (C.ScaleHeight - C.TextHeight(s)) \ 2
    C.Print s
End Sub

Private Sub ApplyLines(ByVal C As Object, ByVal It As FormItem, ByVal Class As String)
    Dim k As Long, key As String, info As PropInfo, w() As String, i As Long
    On Error Resume Next
    If FindProp(Class, "Font", info) Then ApplyFont C, It
    For k = 0 To It.Count - 1
        key = It.Key(k)
        If Shows(key) Then
            Select Case key
            Case "font", "multiline", "scrollbars", "integralheight", "scalemode", "list"
            Case "style": If Class <> "listbox" And Class <> "combobox" Then C.Style = It.Num(key, 0)
            Case "text": If Class <> "combobox" Or It.Num("Style", 0) <> 2 Then C.Text = mDesign.Shown(It, key)
            Case "picture": Set C.Picture = PictureOf(It, key)
            Case "disabledpicture": Set C.DisabledPicture = PictureOf(It, key)
            Case "caption": C.Caption = mDesign.Shown(It, key)
            Case "passwordchar": C.PasswordChar = mDesign.Shown(It, key)
            Case "pattern": C.Pattern = mDesign.Shown(It, key)
            Case Else: CallByName C, key, VbLet, It.Num(key, 0)
            End Select
        End If
    Next
    ' a list without lines shows its name (VB6)
    If Class = "listbox" Or Class = "combobox" Then
        If It.Has("List") Then
            w = Split(mDesign.LinesOf(It, "List"), vbCrLf)
            For i = 0 To UBound(w): C.AddItem w(i): Next
        ElseIf Class = "listbox" Or It.Num("Style", 0) = 2 Then
            C.AddItem It.Name
        End If
        If Class = "combobox" And It.Num("Style", 0) = 2 Then C.ListIndex = 0
    End If
    If Class = "picturebox" And ShowsGrid And Not It.Has("Picture") Then C.AutoRedraw = True
End Sub

Private Sub ApplyFont(ByVal C As Object, ByVal It As FormItem)
    Dim n As String, s As Double
    On Error Resume Next
    n = mDesign.Shown(It, "Font")
    s = Val(It.Part("Font", "Size")): If s = 0 Then s = 8.25
    If C.Font.Name <> n Then C.Font.Name = n
    If Abs(C.Font.Size - s) > 0.1 Then C.Font.Size = s
    C.Font.Bold = Val(It.Part("Font", "Weight")) > 500
    C.Font.Italic = Val(It.Part("Font", "Italic")) <> 0
    C.Font.Underline = Val(It.Part("Font", "Underline")) <> 0
    C.Font.Strikethrough = Val(It.Part("Font", "Strikethrough")) <> 0
End Sub

' The picture that the line Name of It names; Nothing: there is none, or it cannot be read.
Private Function PictureOf(ByVal It As FormItem, ByVal Name As String) As StdPicture
    Dim v As String, s As String
    v = It.Value(Name)
    If v = "" Then Exit Function
    If HasKeyObject(mPictures, v) Then Set PictureOf = mPictures(v): Exit Function
    s = mDesign.Bin.PictureIn(v)
    If s = "" Then Exit Function
    Set PictureOf = PictureFrom(s)
    If Not PictureOf Is Nothing Then mPictures.Add PictureOf, v
End Function

Private Function HasKeyObject(ByVal List As Collection, ByVal Key As String) As Boolean
    Dim o As Object
    On Error GoTo None
    Set o = List(Key)
    HasKeyObject = True
None:
End Function

Private Sub mDesign_Changed()
    On Error GoTo Fault
    ClosePads 0
    Rebuild
    PutPort
    ShowGrips
    Exit Sub
Fault:
    Oops "mDesign_Changed"
End Sub

Private Sub mDesign_Picked()
    On Error GoTo Fault
    ShowGrips
    Exit Sub
Fault:
    Oops "mDesign_Picked"
End Sub

Private Function LiveOf(ByVal It As FormItem) As Object
    Dim k As Long
    For k = 0 To mCount - 1
        If mItem(k) Is It Then Set LiveOf = mLive(k): Exit Function
    Next
End Function

' ---------------------------------------------------------------- the controls that live in the program of LiveDesk (ide/DESIGN.md "Live controls")

' Tells the desk what differs from what it knows: new controls, sizes, surroundings.
Private Sub TellLive()
    Dim k As Long, some As Boolean, q As PropertyBag, s As String, w As Long, h As Long
    If mDesk Is Nothing Then Exit Sub
    For k = 0 To mCount - 1
        If Not mOwn(k) Is Nothing Then some = True: Exit For
    Next
    If Not some Then Exit Sub
    mDesk.Want
    For k = 0 To mCount - 1
        If Not mOwn(k) Is Nothing Then
            SizeOf k, w, h
            If mOwn(k).Id = 0 Then
                AskNew k
            ElseIf w <> mOwn(k).Wide Or h <> mOwn(k).High Then
                Set q = Question("size", k)
                q.WriteProperty "w", w
                q.WriteProperty "h", h
                mDesk.Ask q
                mOwn(k).Wide = w: mOwn(k).High = h
            End If
            If mOwn(k).Id > 0 Then
                s = AroundOf(mItem(k))
                If s <> mOwn(k).Around Then
                    mOwn(k).Around = s
                    Set q = Question("around", k)
                    PutAround q, mItem(k)
                    mDesk.Ask q, False
                End If
            End If
        End If
    Next
    TellSeen
End Sub

Private Function Question(ByVal What As String, ByVal K As Long) As PropertyBag
    Set Question = New PropertyBag
    Question.WriteProperty "do", What
    Question.WriteProperty "id", mOwn(K).Id
End Function

Private Sub SizeOf(ByVal K As Long, ByRef W As Long, ByRef H As Long)
    Dim x As Double, y As Double, cw As Double, ch As Double
    mDesign.GetPlace mItem(K), x, y, cw, ch
    W = CLng(cw / mDot): H = CLng(ch / mDot)
    If W < 1 Then W = 1
    If H < 1 Then H = 1
End Sub

Private Function LookKey(ByVal K As Long) As String
    LookKey = mSign(K) & "|" & mOwn(K).Wide & "|" & mOwn(K).High & "|" & mOwn(K).Around
End Function

' The control is made there. What it looked like the last time is shown at once.
Private Sub AskNew(ByVal K As Long)
    Dim q As PropertyBag, look As StdPicture, o As LiveItem, w As Long, h As Long
    Set o = mOwn(K)
    SizeOf K, w, h
    o.Wide = w: o.High = h
    o.Around = AroundOf(mItem(K))
    o.Sign = mItem(K).Name & "|" & mSign(K)
    If Not o.IsFresh Then Set look = mDesk.LookFor(LookKey(K))
    If Not look Is Nothing Then PutLook K, look
    If Not mDesk.Runs Then Exit Sub
    If mDesk.IsBad(o.Sign) Then PutBox K: Exit Sub
    If Not HasSheet(mItem(K).Class) Then RaiseEvent SheetAsked(mItem(K).Class)
    o.Id = mDesk.NewId(o.Sign)
    o.Seen = InView(K)
    o.Watched = WatchedOf(mItem(K))
    Set q = Question("new", K)
    q.WriteProperty "class", mItem(K).Class
    q.WriteProperty "name", mItem(K).Name
    q.WriteProperty "index", CLng(mItem(K).Num("Index", -1))
    q.WriteProperty "w", w
    q.WriteProperty "h", h
    q.WriteProperty "fresh", o.IsFresh
    q.WriteProperty "seen", o.Seen
    q.WriteProperty "watched", o.Watched
    PutAround q, mItem(K)
    mDesign.ReadOwn mItem(K), q
    mDesk.Ask q
End Sub

Private Function WatchedOf(ByVal It As FormItem) As String
    Dim k As Long, info As PropInfo
    If Not HasSheet(It.Class) Then Exit Function
    For k = 0 To PropCount(It.Class) - 1
        info = PropAt(It.Class, k)
        If info.IsOwn Then WatchedOf = WatchedOf & "|" & info.Name
    Next
    WatchedOf = Mid$(WatchedOf, 2)
End Function

' The code was looked at again: the controls may have other properties.
Public Sub SheetsChanged()
    Dim k As Long, s As String, q As PropertyBag
    If mDesk Is Nothing Then Exit Sub
    For k = 0 To mCount - 1
        If Not mOwn(k) Is Nothing Then
            If Not HasSheet(mItem(k).Class) Then RaiseEvent SheetAsked(mItem(k).Class)
            s = WatchedOf(mItem(k))
            If mOwn(k).Id > 0 And s <> mOwn(k).Watched Then
                mOwn(k).Watched = s
                Set q = Question("watch", k)
                q.WriteProperty "watched", s
                mDesk.Ask q
            End If
        End If
    Next
End Sub

' What the box that It stands on is like: Ambient of the control.
Private Function AroundOf(ByVal It As FormItem) As String
    Dim b As FormItem, k As Long
    Set b = It.Parent
    AroundOf = b.Value("BackColor") & "|" & b.Value("ForeColor") & "|" & b.Num("ScaleMode", 1) & "|"
    For k = 0 To b.Count - 1
        If b.Key(k) = "font" Then AroundOf = AroundOf & b.Raw(k)
    Next
End Function

Private Sub PutAround(ByVal Q As PropertyBag, ByVal It As FormItem)
    Dim b As FormItem, f As StdFont, k As Long, s As String
    Set b = It.Parent
    Q.WriteProperty "back", ColorOf(b, "BackColor", &H8000000F)
    Q.WriteProperty "fore", ColorOf(b, "ForeColor", &H80000012)
    k = b.Num("ScaleMode", 1)
    If k < 0 Or k > 7 Then k = 1
    Q.WriteProperty "units", Choose(k + 1, "User", "Twip", "Point", "Pixel", "Character", "Inch", "Millimeter", "Centimeter")
    Set f = New StdFont
    s = mDesign.Shown(b, "Font")
    f.Name = IIf(s = "", "MS Sans Serif", s)
    f.Size = 8.25
    If Val(b.Part("Font", "Size")) > 0 Then f.Size = Val(b.Part("Font", "Size"))
    If b.Part("Font", "Weight") <> "" Then f.Weight = Val(b.Part("Font", "Weight"))
    f.Italic = Val(b.Part("Font", "Italic")) <> 0
    f.Underline = Val(b.Part("Font", "Underline")) <> 0
    f.Strikethrough = Val(b.Part("Font", "Strikethrough")) <> 0
    Q.WriteProperty "font", f
End Sub

Private Function ColorOf(ByVal It As FormItem, ByVal Name As String, ByVal Default As Long) As Long
    ColorOf = Default
    If It.Value(Name) <> "" Then ColorOf = CLng(Val(It.Value(Name)))
End Function

' Some of the control is where the user can see it now.
Private Function InView(ByVal K As Long) As Boolean
    Dim x As Double, y As Double, x0 As Double, y0 As Double, w As Double, h As Double
    InnerCorner mItem(K).Parent, x0, y0
    mDesign.GetPlace mItem(K), x, y, w, h
    x = x0 + x / mDot: y = y0 + y / mDot
    InView = x < ScaleWidth And y < ScaleHeight And x + w / mDot > 0 And y + h / mDot > 0
End Function

' The program makes pictures only of the controls that are in view.
Private Sub TellSeen()
    Dim k As Long, isIt As Boolean, q As PropertyBag
    If mDesk Is Nothing Then Exit Sub
    For k = 0 To mCount - 1
        If Not mOwn(k) Is Nothing Then
            If mOwn(k).Id > 0 Then
                isIt = InView(k)
                If isIt <> mOwn(k).Seen Then
                    mOwn(k).Seen = isIt
                    Set q = Question("view", k)
                    q.WriteProperty "seen", isIt
                    mDesk.Ask q, False
                End If
            End If
        End If
    Next
End Sub

Private Sub PutLook(ByVal K As Long, ByVal Look As StdPicture)
    If mLive(K).AutoRedraw Then mLive(K).Cls: mLive(K).AutoRedraw = False
    Set mLive(K).Picture = Look
End Sub

' The box with the name instead of the control.
Private Sub PutBox(ByVal K As Long)
    Set mLive(K).Picture = Nothing
    mLive(K).AutoRedraw = True
    mLive(K).Cls
    DrawNamed mLive(K), mItem(K)
End Sub

Private Function PlaceOfId(ByVal Id As Long) As Long
    PlaceOfId = -1
    If Id < 1 Then Exit Function
    For PlaceOfId = 0 To mCount - 1
        If Not mOwn(PlaceOfId) Is Nothing Then If mOwn(PlaceOfId).Id = Id Then Exit Function
    Next
    PlaceOfId = -1
End Function

Private Function PlaceOfItem(ByVal It As FormItem) As Long
    For PlaceOfItem = 0 To mCount - 1
        If mItem(PlaceOfItem) Is It Then If Not mOwn(PlaceOfItem) Is Nothing Then Exit Function
    Next
    PlaceOfItem = -1
End Function

Private Sub mDesk_Answered(ByVal Id As Long, ByVal A As PropertyBag, ByVal Look As StdPicture)
    Dim k As Long, what As String, w As Long, h As Long
    On Error GoTo Fault
    k = PlaceOfId(Id)
    If k < 0 Then Exit Sub
    what = A.ReadProperty("do")
    If what = "new" And A.ReadProperty("error", 0) <> 0 Then
        PutBox k
        mOwn(k).Id = 0
        mDesk.GiveUpOn Id, mOwn(k).Sign
        ' (without the project's own controls the reason is on the line already)
        If mDesk.Missing = "" Then RaiseEvent Said(mItem(k).FullName & ": " & A.ReadProperty("text", ""))
        Exit Sub
    End If
    If Not Look Is Nothing Then
        PutLook k, Look
        ' (a size that was overtaken is not the one to remember)
        If what = "new" Or what = "size" Then If CLng(Look.Width * 1440 / 2540 / mDot) = mOwn(k).Wide Then mDesk.KeepLook LookKey(k), Look
    End If
    If what <> "look" And what <> "size" And A.ReadProperty("error", 0) = 0 Then
        Set mItem(k).Live = A
        RaiseEvent LiveChanged(mItem(k))
    End If
    If what = "new" And mOwn(k).IsFresh Then
        mOwn(k).IsFresh = False
        w = A.ReadProperty("w", 0): h = A.ReadProperty("h", 0)
        If w = mOwn(k).Wide And h = mOwn(k).High Then w = 0
        If w > 0 Then mOwn(k).Wide = w: mOwn(k).High = h
        mDesign.TakeBorn mItem(k), A, w * mDot, h * mDot
        mSign(k) = SignOf(mItem(k)): mSpot(k) = SpotOf(mItem(k))
        mOwn(k).Sign = mItem(k).Name & "|" & mSign(k)
        If w > 0 Then PutAt mLive(k), mItem(k): ShowGrips
    End If
    Exit Sub
Fault:
    Oops "mDesk_Answered"
End Sub

Private Sub mDesk_Ready()
    Dim k As Long
    On Error GoTo Fault
    For k = 0 To mCount - 1
        If Not mOwn(k) Is Nothing Then mOwn(k).Id = 0: AskNew k
    Next
    Exit Sub
Fault:
    Oops "mDesk_Ready"
End Sub

Private Sub mDesk_Lost()
    Dim k As Long
    On Error GoTo Fault
    For k = 0 To mCount - 1
        If Not mOwn(k) Is Nothing Then mOwn(k).Id = 0
    Next
    Exit Sub
Fault:
    Oops "mDesk_Lost"
End Sub

' The live control It gets a value (Designer.OwnSet). False: it does not live.
Public Function SetOwn(ByVal It As FormItem, ByVal Name As String, ByVal Value As Variant, ByRef Problem As String) As Boolean
    Dim k As Long, q As PropertyBag, a As PropertyBag
    k = PlaceOfItem(It)
    If k < 0 Or mDesk Is Nothing Then Exit Function
    If mOwn(k).Id = 0 Or Not mDesk.Runs Then Exit Function
    Set q = Question("set", k)
    q.WriteProperty "name", Name
    q.WriteProperty "value", Value
    Set a = mDesk.AskNow(q)
    If a Is Nothing Then Problem = It.FullName & " does not answer": Exit Function
    If a.ReadProperty("error", 0) <> 0 Then Problem = a.ReadProperty("text", ""): Exit Function
    SetOwn = True
    mDesign.WriteOwn It, a
    KeepSign k
End Function

' Its lines are the control's own now: it is not made again for them.
Private Sub KeepSign(ByVal K As Long)
    mSign(K) = SignOf(mItem(K))
    mOwn(K).Sign = mItem(K).Name & "|" & mSign(K)
End Sub

' The dialog with the property pages of It, over the window at X1 to Y2 of the screen. "" or why there is none.
Public Function OpenPages(ByVal It As FormItem, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Owner As LongLong) As String
    Dim k As Long, q As PropertyBag, a As PropertyBag
    k = PlaceOfItem(It)
    If k >= 0 And Not mDesk Is Nothing Then If mOwn(k).Id > 0 And mDesk.Runs Then Set q = Question("pages", k)
    If q Is Nothing Then
        OpenPages = It.FullName & " is not alive: its property pages cannot be shown"
        If Not mDesk Is Nothing Then If mDesk.Missing <> "" Then OpenPages = OpenPages & "." & vbCrLf & vbCrLf & mDesk.Missing
        Exit Function
    End If
    q.WriteProperty "owner", Owner
    q.WriteProperty "dark", PageColors()
    q.WriteProperty "x1", X1: q.WriteProperty "y1", Y1: q.WriteProperty "x2", X2: q.WriteProperty "y2", Y2
    Set a = mDesk.AskPages(q)
    If a Is Nothing Then Exit Function
    If a.ReadProperty("error", 0) <> 0 Then OpenPages = IIf(a.ReadProperty("error") = 438, It.FullName & " has no property pages", a.ReadProperty("text", "")): Exit Function
    k = PlaceOfItem(It)
    If k < 0 Then Exit Function
    mDesign.WriteOwn It, a
    KeepSign k
    mDesign.CommitPages
End Function

' ---------------------------------------------------------------- where things are

' The upper left corner of the inside of Box, in dots of this control.
Private Sub InnerCorner(ByVal Box As FormItem, ByRef X As Double, ByRef Y As Double)
    Dim px As Double, py As Double, w As Double, h As Double, e As Long
    If Box Is mDesign.Root Then X = Port.Left + 1: Y = Port.Top + 1 + TitleHigh() + MenuHigh(): Exit Sub
    InnerCorner Box.Parent, X, Y
    mDesign.GetPlace Box, px, py, w, h
    If LCase$(Box.OwnClass1) = "picturebox" Then If Box.Num("BorderStyle", 1) = 1 Then e = IIf(Box.Num("Appearance", 1) = 1, 2, 1)
    X = X + CLng(px / mDot) + e: Y = Y + CLng(py / mDot) + e
End Sub

' What the point lies on: the one in front, on the innermost box; the form itself; Nothing: beside the form.
Private Function HitAt(ByVal X As Double, ByVal Y As Double) As FormItem
    Dim x0 As Double, y0 As Double, w As Long, h As Long
    InnerCorner mDesign.Root, x0, y0
    SheetSize w, h
    If X < Port.Left Or Y < Port.Top Or X >= x0 + w + 1 Or Y >= y0 + h + 1 Then Exit Function
    If Y < y0 Then Set HitAt = mDesign.Root: Exit Function
    Set HitAt = HitOn(mDesign.Root, (X - x0) * mDot, (Y - y0) * mDot)
End Function

' X, Y in twips from the inner corner of Box.
Private Function HitOn(ByVal Box As FormItem, ByVal X As Double, ByVal Y As Double) As FormItem
    Dim c As FormItem, cx As Double, cy As Double, cw As Double, ch As Double, e As Double
    For Each c In Box.Kids
        If mDesign.Tree.LayerOf(c) < 2 Then
            If LCase$(c.OwnClass1) = "line" Then
                If OnLine(c, X, Y) Then Set HitOn = c: Exit Function
            Else
                mDesign.GetPlace c, cx, cy, cw, ch
                If X >= cx And Y >= cy And X < cx + cw And Y < cy + ch Then
                    If IsBox(c.OwnClass1) Then
                        If LCase$(c.OwnClass1) = "picturebox" And c.Num("BorderStyle", 1) = 1 Then e = 2 * mDot
                        Set HitOn = HitOn(c, X - cx - e, Y - cy - e)
                    Else
                        Set HitOn = c
                    End If
                    Exit Function
                End If
            End If
        End If
    Next
    Set HitOn = Box
End Function

Private Function OnLine(ByVal It As FormItem, ByVal X As Double, ByVal Y As Double) As Boolean
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, n As Double, t As Double
    mDesign.GetEnds It, x1, y1, x2, y2
    n = (x2 - x1) ^ 2 + (y2 - y1) ^ 2
    If n > 0 Then t = ((X - x1) * (x2 - x1) + (Y - y1) * (y2 - y1)) / n
    If t < 0 Then t = 0
    If t > 1 Then t = 1
    OnLine = (X - x1 - t * (x2 - x1)) ^ 2 + (Y - y1 - t * (y2 - y1)) ^ 2 <= (4 * mDot) ^ 2
End Function

' ---------------------------------------------------------------- handles, outlines, lines for level edges

Private Sub ShowGrips()
    Dim k As Long, it As FormItem, first As Long, x As Double, y As Double, w As Double, h As Double, n As Long
    n = mGrips
    mGrips = 0
    If Not mDesign Is Nothing And mMode <> M_MOVE And mMode <> M_SIZE And Not mTabs Then
        If mDesign.PickedCount = 0 Then
            GripsFor mDesign.Root, True
        Else
            first = 1
            If mDesign.PickedCount > 100 Then first = mDesign.PickedCount - 99
            For k = first To mDesign.PickedCount
                GripsFor mDesign.PickedAt(k), k = mDesign.PickedCount
            Next
        End If
    End If
    For k = mGrips + 1 To n
        Grip(k).Visible = False
    Next
    ShowMarks
    If mDesign Is Nothing Then Exit Sub
    Set it = mDesign.Lead
    If mDesign.Tree.LayerOf(it) = 2 Then RaiseEvent Noted(""): Exit Sub
    mDesign.GetPlace it, x, y, w, h
    If LCase$(it.OwnClass1) = "line" Then mDesign.GetEnds it, x, y, w, h: Note it, x, y, w - x, h - y Else Note it, x, y, w, h
End Sub

Private Sub GripsFor(ByVal It As FormItem, ByVal Leading As Boolean)
    Dim x As Double, y As Double, w As Double, h As Double, x0 As Double, y0 As Double, k As Long, gx As Double, gy As Double, isOn As Boolean, wide As Long, high As Long
    If It Is mDesign.Root Then
        SheetSize wide, high
        x0 = Port.Left: y0 = Port.Top: w = Port.Width: h = Port.Height
        For k = 0 To 7
            PlaceGrip It, k, x0, y0, w, h, True, k = 3 Or k = 4 Or k = 5
        Next
        Exit Sub
    End If
    If mDesign.Tree.LayerOf(It) = 2 Then Exit Sub
    InnerCorner It.Parent, x0, y0
    If LCase$(It.OwnClass1) = "line" Then
        mDesign.GetEnds It, x, y, w, h
        For k = 8 To 9
            gx = x0 + CLng(IIf(k = 8, x, w) / mDot): gy = y0 + CLng(IIf(k = 8, y, h) / mDot)
            PutGrip It, k, gx, gy, Leading, True
        Next
        Exit Sub
    End If
    mDesign.GetPlace It, x, y, w, h
    x0 = x0 + CLng(x / mDot): y0 = y0 + CLng(y / mDot)
    w = CLng(w / mDot): h = CLng(h / mDot)
    For k = 0 To 7
        isOn = mDesign.CanSize(It) And Not mDesign.Locked
        If mDesign.HasOwnHeight(It) Then If k <> 3 And k <> 7 Then isOn = False
        PlaceGrip It, k, x0, y0, w, h, Leading, isOn
    Next
End Sub

Private Sub PlaceGrip(ByVal It As FormItem, ByVal Side As Long, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double, ByVal Leading As Boolean, ByVal IsOn As Boolean)
    Dim gx As Double, gy As Double, e As Long
    e = Dp(6) \ 2
    Select Case Side
    Case 0, 6, 7: gx = X - e
    Case 1, 5: gx = X + W / 2
    Case Else: gx = X + W + e - 1
    End Select
    Select Case Side
    Case 0, 1, 2: gy = Y - e
    Case 3, 7: gy = Y + H / 2
    Case Else: gy = Y + H + e - 1
    End Select
    PutGrip It, Side, gx, gy, Leading, IsOn
End Sub

' A small box around X, Y.
Private Sub PutGrip(ByVal It As FormItem, ByVal Side As Long, ByVal X As Double, ByVal Y As Double, ByVal Leading As Boolean, ByVal IsOn As Boolean)
    Dim s As Long, k As Long
    s = Dp(6)
    mGrips = mGrips + 1
    k = mGrips
    If k > mGripsMade Then
        Load Grip(k)
        mGripsMade = k
        If k > UBound(mGripItem) Then ReDim Preserve mGripItem(0 To 2 * k): ReDim Preserve mGripSide(0 To 2 * k)
        Grip(k).ZOrder 0
    End If
    Set mGripItem(k) = It
    mGripSide(k) = IIf(IsOn, Side, -1)
    With Grip(k)
        .BackColor = IIf(Not IsOn And Side < 8, cThumb, IIf(Leading, cNavy, cSoft))
        .MousePointer = IIf(IsOn, Choose(Side + 1, 8, 7, 6, 9, 8, 7, 6, 9, 5, 5), vbArrow)
        .Move X - s \ 2, Y - s \ 2, s, s
        .Visible = True
    End With
End Sub

Private Sub PutEdge(ByVal Index As Long, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double, ByVal Color As Long)
    Do While mEdgesMade < Index
        mEdgesMade = mEdgesMade + 1
        Load Edge(mEdgesMade)
    Loop
    With Edge(Index)
        .BackColor = Color
        .Move X, Y, IIf(W < 1, 1, W), IIf(H < 1, 1, H)
        .ZOrder 0
        .Visible = True
    End With
End Sub

Private Sub HideEdges(ByVal First As Long, ByVal Last As Long)
    Dim k As Long
    For k = First To Last
        If k <= mEdgesMade Then Edge(k).Visible = False
    Next
End Sub

' A rectangle of four thin windows, in dots.
Private Sub Outline(ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    PutEdge 1, X, Y, W, 1, cNavy
    PutEdge 2, X, Y + H - 1, W, 1, cNavy
    PutEdge 3, X, Y, 1, H, cNavy
    PutEdge 4, X + W - 1, Y, 1, H, cNavy
End Sub

' Lines where an edge of the place (in twips on Box) is level with one of another control.
Private Sub ShowLevels(ByVal Box As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    Dim c As FormItem, cx As Double, cy As Double, cw As Double, ch As Double, lo(0 To 3) As Double, hi(0 To 3) As Double, at(0 To 3) As Double, isOn(0 To 3) As Boolean, k As Long, j As Long, x0 As Double, y0 As Double, a As Double
    at(0) = X: at(1) = X + W: at(2) = Y: at(3) = Y + H
    For Each c In Box.Kids
        If mDesign.Tree.LayerOf(c) < 2 And Not mDesign.IsPicked(c) And LCase$(c.OwnClass1) <> "line" Then
            mDesign.GetPlace c, cx, cy, cw, ch
            For k = 0 To 3
                For j = 0 To 1
                    If k < 2 Then a = cx + j * cw Else a = cy + j * ch
                    If Abs(a - at(k)) < mDot / 2 Then
                        If Not isOn(k) Then isOn(k) = True: lo(k) = IIf(k < 2, Y, X): hi(k) = IIf(k < 2, Y + H, X + W)
                        If k < 2 Then
                            If cy < lo(k) Then lo(k) = cy
                            If cy + ch > hi(k) Then hi(k) = cy + ch
                        Else
                            If cx < lo(k) Then lo(k) = cx
                            If cx + cw > hi(k) Then hi(k) = cx + cw
                        End If
                    End If
                Next
            Next
        End If
    Next
    InnerCorner Box, x0, y0
    For k = 0 To 3
        If Not isOn(k) Then
            HideEdges 5 + k, 5 + k
        ElseIf k < 2 Then
            PutEdge 5 + k, x0 + CLng(at(k) / mDot) - k, y0 + lo(k) / mDot - Dp(6), 1, (hi(k) - lo(k)) / mDot + Dp(12), RGB(214, 60, 140)
        Else
            PutEdge 5 + k, x0 + lo(k) / mDot - Dp(6), y0 + CLng(at(k) / mDot) - (k - 2), (hi(k) - lo(k)) / mDot + Dp(12), 1, RGB(214, 60, 140)
        End If
    Next
End Sub

' Place and size in the units of the box, for the toolbar.
Private Sub Note(ByVal It As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    Dim ux As Double, uy As Double, ox As Double, oy As Double
    If It Is mDesign.Root Then
        RaiseEvent Noted(mDesign.SizeText(W) & " x " & mDesign.SizeText(H))
    Else
        mDesign.UnitsOf It.Parent, ux, uy, ox, oy
        RaiseEvent Noted(mDesign.SizeText(X / ux + ox) & ", " & mDesign.SizeText(Y / uy + oy) & "    " & mDesign.SizeText(W / ux) & " x " & mDesign.SizeText(H / uy))
    End If
End Sub

' ---------------------------------------------------------------- the tab order

Public Property Get TabOrder() As Boolean
    TabOrder = mTabs
End Property

Public Property Let TabOrder(ByVal Yes As Boolean)
    If mDesign Is Nothing Then Exit Property
    If mMode <> M_NONE Then StopMode
    ClosePads 0
    mTabs = Yes
    mTabNext = 0
    ShowGrips
    RaiseEvent ToolDone
End Property

' The numbers, each at the upper left corner of its control. Those that were clicked have the colour of what is active.
Private Sub ShowMarks()
    Dim list As Collection, k As Long, n As Long, it As FormItem, x As Double, y As Double, w As Double, h As Double, x0 As Double, y0 As Double, s As String
    n = mMarks
    mMarks = 0
    If mTabs And Not mDesign Is Nothing Then
        Set list = mDesign.ControlsByTab(False)
        For k = 1 To mTabNext                             ' (Undo takes the last ones back)
            If k > list.Count Then mTabNext = k - 1: Exit For
            If TabNameOf(list(k)) <> mGiven(k) Then mTabNext = k - 1: Exit For
        Next
        If mMarksMade = 0 Then ReDim mMarkOf(0 To 0)
        If list.Count > UBound(mMarkOf) Then ReDim Preserve mMarkOf(0 To list.Count)
        For Each it In list
            mMarks = mMarks + 1
            If mMarks > mMarksMade Then mMarksMade = mMarks: Load TabMark(mMarks)
            Set mMarkOf(mMarks) = it
            InnerCorner it.Parent, x0, y0
            mDesign.GetPlace it, x, y, w, h
            s = CStr(mMarks - 1)
            With TabMark(mMarks)
                .Font.Name = UiFace: .Font.Size = UiPoints
                .BackColor = IIf(mMarks <= mTabNext, cNavy, cTip)
                .ForeColor = IIf(mMarks <= mTabNext, vbWhite, cTipInk)
                .Move x0 + CLng(x / mDot), y0 + CLng(y / mDot), .TextWidth(s) + Dp(10), .TextHeight(s) + Dp(2)
                .Cls
                TabMark(mMarks).Line (0, 0)-(.ScaleWidth - 1, .ScaleHeight - 1), cEdge, B
                .CurrentX = Dp(5): .CurrentY = Dp(1)
                TabMark(mMarks).Print s;
                .ZOrder 0
                .Visible = True
            End With
        Next
    End If
    For k = mMarks + 1 To n
        TabMark(k).Visible = False
        Set mMarkOf(k) = Nothing
    Next
End Sub

' It gets the next number.
Private Function TabNameOf(ByVal It As FormItem) As String
    TabNameOf = It.Name & "(" & It.Num("Index", -1) & ")"
End Function

Private Sub GiveTab(ByVal It As FormItem)
    Dim list As Collection, k As Long, at As Long
    Set list = mDesign.ControlsByTab(False)
    For k = 1 To list.Count
        If list(k) Is It Then at = k
    Next
    If at = 0 Then Exit Sub
    If at <= mTabNext Then mTabNext = 0                   ' (clicked before: the count begins again)
    If Not MayChange() Then Exit Sub
    list.Remove at
    k = mTabNext + 1
    mTabNext = 0
    If k > list.Count Then list.Add It Else list.Add It, , k
    mDesign.PutTabOrder list
    If k = 1 Then ReDim mGiven(1 To 1) Else ReDim Preserve mGiven(1 To k)
    mGiven(k) = TabNameOf(It)
    If k < list.Count Then mTabNext = k
    ShowGrips
End Sub

Private Sub TabMark_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    RaiseEvent Entered
    If Button = 1 Then GiveTab mMarkOf(Index)
    Exit Sub
Fault:
    Oops "TabMark_MouseDown"
End Sub

' ---------------------------------------------------------------- the mouse

Private Function MayChange() As Boolean
    Dim no As Boolean
    RaiseEvent BeforeChange(no)
    MayChange = Not no
End Function

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim hit As FormItem
    On Error GoTo Fault
    If mDesign Is Nothing Then Exit Sub
    RaiseEvent Entered
    If mMode <> M_NONE Then StopMode: Exit Sub
    If mTool = "" Then If MenuPressed(X, Y, Button) Then Exit Sub
    ClosePads 0
    Set hit = HitAt(X, Y)
    If mTabs Then
        If Button = 1 And Not hit Is Nothing Then GiveTab hit
        If Button = 2 Then RaiseEvent MenuAsked
        Exit Sub
    End If
    mX = X: mY = Y: mShift = Shift
    If Button = 2 Then
        If hit Is Nothing Then Set hit = mDesign.Root
        If Not mDesign.IsPicked(hit) Then mDesign.Pick hit
        RaiseEvent MenuAsked
        Exit Sub
    End If
    If Button <> 1 Then Exit Sub
    If mTool <> "" Then
        If hit Is Nothing Then Exit Sub
        If Not IsBox(hit.OwnClass1) Then Set hit = hit.Parent
        Set mBox = hit
        mMode = M_DRAW
        SetFrom mX, mY
        Exit Sub
    End If
    If hit Is Nothing Then mDesign.Pick Nothing: Exit Sub
    Set mHit = hit
    If (Shift And 3) <> 0 Then
        If IsBox(hit.OwnClass1) Then Set mBox = hit Else Set mBox = hit.Parent
        mMode = M_PRESS
        Exit Sub
    End If
    If hit Is mDesign.Root Then
        mDesign.Pick Nothing
        Set mBox = hit
    ElseIf mDesign.IsPicked(hit) Then
        mDesign.PickAlso hit, True
    Else
        mDesign.Pick hit
    End If
    mMode = M_PRESS
    Exit Sub
Fault:
    Oops "UserControl_MouseDown"
End Sub

' Where drawing begins on mBox, on the grid.
Private Sub SetFrom(ByVal X As Double, ByVal Y As Double)
    Dim x0 As Double, y0 As Double
    InnerCorner mBox, x0, y0
    mFromX = mDesign.Snapped((X - x0) * mDot, mDesign.GridX): mFromY = mDesign.Snapped((Y - y0) * mDot, mDesign.GridY)
    mAtX = mFromX: mAtY = mFromY: mAtW = 0: mAtH = 0
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mMode <> M_NONE Then Moving X, Y
    Exit Sub
Fault:
    StopMode
    Oops "UserControl_MouseMove"
End Sub

Private Sub Moving(ByVal X As Double, ByVal Y As Double)
    Dim x0 As Double, y0 As Double, k As Long, it As FormItem, cx As Double, cy As Double, cw As Double, ch As Double, dx As Double, dy As Double
    If mMode = M_PRESS Then
        If Abs(X - mX) < 3 And Abs(Y - mY) < 3 Then Exit Sub
        If (mShift And 3) <> 0 Or mHit Is mDesign.Root Then
            mMode = M_RUBBER
        Else
            If mDesign.Locked Then Exit Sub
            If Not MayChange() Then mMode = M_NONE: Exit Sub
            mDesign.GetPlace mDesign.Lead, mFromX, mFromY, mFromW, mFromH
            mAtX = mFromX: mAtY = mFromY
            mMode = M_MOVE
            ShowGrips
        End If
    End If
    Select Case mMode
    Case M_RUBBER
        Outline Least(mX, X), Least(mY, Y), Abs(X - mX) + 1, Abs(Y - mY) + 1
    Case M_DRAW
        InnerCorner mBox, x0, y0
        cx = mDesign.Snapped((X - x0) * mDot, mDesign.GridX): cy = mDesign.Snapped((Y - y0) * mDot, mDesign.GridY)
        mAtW = cx - mFromX: mAtH = cy - mFromY
        mAtX = Least(cx, mFromX): mAtY = Least(cy, mFromY)
        Outline x0 + CLng(mAtX / mDot), y0 + CLng(mAtY / mDot), Abs(mAtW) / mDot, Abs(mAtH) / mDot
        ShowLevels mBox, mAtX, mAtY, Abs(mAtW), Abs(mAtH)
        RaiseEvent Noted(mDesign.SizeText(mAtX) & ", " & mDesign.SizeText(mAtY) & "    " & mDesign.SizeText(Abs(mAtW)) & " x " & mDesign.SizeText(Abs(mAtH)))
    Case M_MOVE
        cx = mFromX + (X - mX) * mDot: cy = mFromY + (Y - mY) * mDot
        cx = mDesign.Snapped(cx, mDesign.GridX): cy = mDesign.Snapped(cy, mDesign.GridY)
        ' (a side that the mouse leaves alone stays where it was, also when it is off the grid)
        If Abs(X - mX) < 3 Then cx = mFromX
        If Abs(Y - mY) < 3 Then cy = mFromY
        If cx = mAtX And cy = mAtY Then Exit Sub
        mAtX = cx: mAtY = cy
        dx = cx - mFromX: dy = cy - mFromY
        For k = 1 To mDesign.PickedCount
            Set it = mDesign.PickedAt(k)
            If it.Num("Align", 0) = 0 Then
                If LCase$(it.OwnClass1) = "line" Then
                    mDesign.GetEnds it, cx, cy, cw, ch
                    PutLive LiveOf(it), it, cx + dx, cy + dy, cw + dx, ch + dy
                Else
                    mDesign.GetPlace it, cx, cy, cw, ch
                    PutLive LiveOf(it), it, cx + dx, cy + dy, cw, ch
                End If
            End If
        Next
        ShowLevels mDesign.Lead.Parent, mAtX, mAtY, mFromW, mFromH
        Note mDesign.Lead, mAtX, mAtY, mFromW, mFromH
    Case M_SIZE
        Sizing X, Y
    End Select
End Sub

Private Function Least(ByVal A As Double, ByVal B As Double) As Double
    If A < B Then Least = A Else Least = B
End Function

Private Sub Sizing(ByVal X As Double, ByVal Y As Double)
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double, dx As Double, dy As Double, x0 As Double, y0 As Double
    dx = (X - mX) * mDot: dy = (Y - mY) * mDot
    x1 = mFromX: y1 = mFromY
    If mSide >= 8 Then
        ' a line: From is one end, the size leads to the other
        x2 = mFromW: y2 = mFromH
        If mSide = 8 Then
            x1 = mDesign.Snapped(x1 + dx, mDesign.GridX): y1 = mDesign.Snapped(y1 + dy, mDesign.GridY)
        Else
            x2 = mDesign.Snapped(x2 + dx, mDesign.GridX): y2 = mDesign.Snapped(y2 + dy, mDesign.GridY)
        End If
        mAtX = x1: mAtY = y1: mAtW = x2: mAtH = y2
        PutLive LiveOf(mWhat), mWhat, x1, y1, x2, y2
        Note mWhat, x1, y1, x2 - x1, y2 - y1
        Exit Sub
    End If
    x2 = x1 + mFromW: y2 = y1 + mFromH
    Select Case mSide
    Case 0, 6, 7: x1 = mDesign.Snapped(x1 + dx, mDesign.GridX): If x1 > x2 Then x1 = x2
    Case 2, 3, 4: x2 = mDesign.Snapped(x2 + dx, mDesign.GridX): If x2 < x1 Then x2 = x1
    End Select
    Select Case mSide
    Case 0, 1, 2: y1 = mDesign.Snapped(y1 + dy, mDesign.GridY): If y1 > y2 Then y1 = y2
    Case 4, 5, 6: y2 = mDesign.Snapped(y2 + dy, mDesign.GridY): If y2 < y1 Then y2 = y1
    End Select
    mAtX = x1: mAtY = y1: mAtW = x2 - x1: mAtH = y2 - y1
    If mWhat Is mDesign.Root Then
        Outline Port.Left, Port.Top, mAtW / mDot + 2, mAtH / mDot + 2 + TitleHigh() + MenuHigh()
    Else
        PutLive LiveOf(mWhat), mWhat, mAtX, mAtY, mAtW, mAtH
        InnerCorner mWhat.Parent, x0, y0
        Outline x0 + CLng(mAtX / mDot), y0 + CLng(mAtY / mDot), mAtW / mDot, mAtH / mDot
        ShowLevels mWhat.Parent, mAtX, mAtY, mAtW, mAtH
    End If
    Note mWhat, mAtX, mAtY, mAtW, mAtH
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mMode <> M_NONE Then Ending X, Y
    Exit Sub
Fault:
    StopMode
    Oops "UserControl_MouseUp"
End Sub

Private Sub Ending(ByVal X As Double, ByVal Y As Double)
    Dim m As Long, x0 As Double, y0 As Double, w As Double, h As Double, s As String
    m = mMode
    mMode = M_NONE
    HideEdges 1, 8
    Select Case m
    Case M_PRESS
        If (mShift And 3) <> 0 And Not mHit Is mDesign.Root Then mDesign.PickAlso mHit
    Case M_RUBBER
        InnerCorner mBox, x0, y0
        mDesign.PickInside mBox, (Least(mX, X) - x0) * mDot, (Least(mY, Y) - y0) * mDot, Abs(X - mX) * mDot, Abs(Y - mY) * mDot, (mShift And 3) <> 0
    Case M_MOVE
        If mAtX = mFromX And mAtY = mFromY Then ShowGrips Else mDesign.MoveBy mAtX - mFromX, mAtY - mFromY
    Case M_SIZE
        If mSide >= 8 Then
            mDesign.PutLineEnds mWhat, mAtX, mAtY, mAtW, mAtH
        ElseIf mWhat Is mDesign.Root Then
            mDesign.SizeForm mAtW, mAtH
        Else
            mDesign.PutBox mWhat, mAtX, mAtY, mAtW, mAtH
        End If
        ShowGrips
    Case M_DRAW
        s = mTool
        w = mAtW: h = mAtH
        If Abs(w) < 60 And Abs(h) < 60 Then mDesign.FirstSize s, w, h
        PutNew s, mBox, IIf(LCase$(s) = "vb.line", mFromX, mAtX), IIf(LCase$(s) = "vb.line", mFromY, mAtY), w, h
    End Select
End Sub

Private Sub PutNew(ByVal Class As String, ByVal Box As FormItem, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double)
    Dim s As String, it As FormItem
    s = mDesign.MayStandOn(Class, Box)
    If s <> "" Then RaiseEvent Said(s): Exit Sub
    If Not MayChange() Then Exit Sub
    If LCase$(Class) <> "vb.line" Then W = Abs(W): H = Abs(H)
    RaiseEvent ControlNew(Class)
    Set it = mDesign.AddControl(Class, Box, X, Y, W, H)
    If Not mKeepTool Then UseTool "", False: RaiseEvent ToolDone
End Sub

' A double click in the toolbox: one of the first size in the middle of the form.
Public Sub PutInMiddle(ByVal Class As String)
    Dim w As Double, h As Double, iw As Double, ih As Double, box As FormItem
    If mDesign Is Nothing Then Exit Sub
    Set box = mDesign.Root
    mDesign.FirstSize Class, w, h
    mDesign.InnerSize box, iw, ih
    mKeepTool = False
    PutNew Class, box, Int((iw - w) / 2 / mDot + 0.5) * mDot, Int((ih - h) / 2 / mDot + 0.5) * mDot, w, h
End Sub

' Esc, or something unexpected: all is as before.
Private Sub StopMode()
    Dim k As Long, m As Long
    m = mMode
    mMode = M_NONE
    HideEdges 1, 8
    If m = M_MOVE Or m = M_SIZE Then
        For k = 0 To mCount - 1
            If mDesign.IsPicked(mItem(k)) Or mItem(k) Is mWhat Then PutAt mLive(k), mItem(k)
        Next
    End If
    ShowGrips
End Sub

Private Sub Grip_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    RaiseEvent Entered
    If Button <> 1 Or mGripSide(Index) < 0 Then Exit Sub
    If mDesign.Locked And Not mGripItem(Index) Is mDesign.Root Then Exit Sub
    If Not MayChange() Then Exit Sub
    Set mWhat = mGripItem(Index)
    mSide = mGripSide(Index)
    mX = Grip(Index).Left + X: mY = Grip(Index).Top + Y
    If mSide >= 8 Then mDesign.GetEnds mWhat, mFromX, mFromY, mFromW, mFromH Else mDesign.GetPlace mWhat, mFromX, mFromY, mFromW, mFromH
    mAtX = mFromX: mAtY = mFromY: mAtW = mFromW: mAtH = mFromH
    mMode = M_SIZE
    Exit Sub
Fault:
    Oops "Grip_MouseDown"
End Sub

Private Sub Grip_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mMode = M_SIZE Then Moving Grip(Index).Left + X, Grip(Index).Top + Y
    Exit Sub
Fault:
    StopMode
    Oops "Grip_MouseMove"
End Sub

Private Sub Grip_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mMode = M_SIZE Then Ending Grip(Index).Left + X, Grip(Index).Top + Y
    Exit Sub
Fault:
    StopMode
    Oops "Grip_MouseUp"
End Sub

Private Sub UserControl_DblClick()
    Dim it As FormItem
    On Error GoTo Fault
    If mDesign Is Nothing Or mTool <> "" Or mTabs Then Exit Sub
    Set it = HitAt(mX, mY)
    If mMode <> M_NONE Then StopMode
    If it Is Nothing Then Exit Sub
    RaiseEvent Opened(it)
    Exit Sub
Fault:
    Oops "UserControl_DblClick"
End Sub

' ---------------------------------------------------------------- the form's menus

' A press on the menu bar of the form: the menu opens, as in VB6. One without a submenu shows its code.
Private Function MenuPressed(ByVal X As Double, ByVal Y As Double, ByVal Button As Integer) As Boolean
    Dim c As FormItem, px As Long, w As Long, s As String, was As FormItem
    If MenuHigh() = 0 Then Exit Function
    If Y < Port.Top + 1 + TitleHigh() Or Y >= Port.Top + 1 + TitleHigh() + MenuHigh() Or X < Port.Left Then Exit Function
    px = Port.Left + Dp(8)
    For Each c In mDesign.Root.Kids
        If mDesign.Tree.LayerOf(c) = 2 And c.Num("Visible", -1) <> 0 Then
            s = PlainCaption(c)
            w = Port.TextWidth(s) + Dp(14)
            If X >= px - Dp(7) And X < px + w - Dp(7) Then
                If mPads > 0 Then Set was = mPadOf(0)
                ClosePads 0
                MenuPressed = True
                MenuChosen c, px - Dp(7), Port.Top + 1 + TitleHigh() + MenuHigh(), 0, Button, was
                Exit Function
            End If
            px = px + w
        End If
    Next
End Function

' It was pressed: Properties shows it, its submenu opens at X, Y as pad Level, or its code is shown.
Private Sub MenuChosen(ByVal It As FormItem, ByVal X As Long, ByVal Y As Long, ByVal Level As Long, ByVal Button As Integer, ByVal Was As FormItem)
    mDesign.Pick It
    If Button = 2 Then RaiseEvent MenuAsked: Exit Sub
    If It.Kids.Count = 0 Then
        ClosePads 0
        If mDesign.Shown(It, "Caption") <> "-" Then RaiseEvent Opened(It)
    ElseIf Not It Is Was Then
        OpenPad It, X, Y, Level
    End If
End Sub

Private Function PlainCaption(ByVal It As FormItem) As String
    PlainCaption = Replace(Replace(Replace(mDesign.Shown(It, "Caption"), "&&", vbNullChar), "&", ""), vbNullChar, "&")
End Function

Private Sub OpenPad(ByVal It As FormItem, ByVal X As Long, ByVal Y As Long, ByVal Level As Long)
    Dim c As FormItem, w As Long, h As Long, a As Long, k As Long
    If Level >= mPadsMade Then
        If Level > 0 Then Load MenuPad(Level)
        ReDim Preserve mPadOf(0 To Level): ReDim Preserve mPadHot(0 To Level)
        mPadsMade = Level + 1
    End If
    Set mPadOf(Level) = It
    mPadHot(Level) = -1
    mPads = Level + 1
    With MenuPad(Level)
        .Font.Name = UiFace: .Font.Size = UiPoints
        For Each c In It.Kids
            a = .TextWidth(Replace(PlainCaption(c), vbTab, "    ")) + Dp(56)
            If c.Has("Shortcut") Then a = a + .TextWidth(mDesign.Shown(c, "Shortcut")) + Dp(16)
            If a > w Then w = a
            h = h + ItemHigh(c)
        Next
        w = w + 2: h = h + Dp(4) + 2
        If X + w > ScaleWidth Then X = ScaleWidth - w
        If X < 0 Then X = 0
        If Y + h > ScaleHeight Then Y = IIf(ScaleHeight > h, ScaleHeight - h, 0)
        .Move X, Y, w, h
        DrawPad Level
        .ZOrder 0
        .Visible = True
    End With
End Sub

Private Function ItemHigh(ByVal It As FormItem) As Long
    ItemHigh = IIf(mDesign.Shown(It, "Caption") = "-", Dp(7), Dp(22))
End Function

' As the item will look; one that is not visible at the start is shown too, in soft letters.
Private Sub DrawPad(ByVal Level As Long)
    Dim c As FormItem, y As Long, h As Long, k As Long, s As String, x As Long, ink As Long
    With MenuPad(Level)
        .BackColor = MENU_FACE
        .Cls
        MenuPad(Level).Line (0, 0)-(.ScaleWidth - 1, .ScaleHeight - 1), MENU_EDGE, B
        y = 1 + Dp(2)
        For Each c In mPadOf(Level).Kids
            h = ItemHigh(c)
            If k = mPadHot(Level) Then MenuPad(Level).Line (2, y)-(.ScaleWidth - 3, y + h - 1), vbHighlight, BF
            If mDesign.Shown(c, "Caption") = "-" Then
                MenuPad(Level).Line (Dp(6), y + h \ 2)-(.ScaleWidth - Dp(6), y + h \ 2), MENU_EDGE
            Else
                ink = IIf(k = mPadHot(Level), vbHighlightText, MENU_INK)
                If c.Num("Enabled", -1) = 0 Or c.Num("Visible", -1) = 0 Then ink = MENU_SOFT
                .ForeColor = ink
                .CurrentX = Dp(26): .CurrentY = y + (h - .TextHeight("Ag")) \ 2
                MenuPad(Level).Print Replace(PlainCaption(c), vbTab, "    ")
                If c.Has("Shortcut") Then
                    s = mDesign.Shown(c, "Shortcut")
                    .CurrentX = .ScaleWidth - Dp(20) - .TextWidth(s): .CurrentY = y + (h - .TextHeight("Ag")) \ 2
                    MenuPad(Level).Print s
                End If
                If c.Num("Checked", 0) <> 0 Then
                    x = Dp(9)
                    MenuPad(Level).Line (x, y + h \ 2)-(x + Dp(3), y + h \ 2 + Dp(3)), ink
                    MenuPad(Level).Line -(x + Dp(9), y + h \ 2 - Dp(4)), ink
                End If
                If c.Kids.Count > 0 Then
                    x = .ScaleWidth - Dp(13)
                    MenuPad(Level).Line (x, y + h \ 2 - Dp(4))-(x + Dp(4), y + h \ 2), ink
                    MenuPad(Level).Line -(x - 1, y + h \ 2 + Dp(4) + 1), ink
                End If
            End If
            y = y + h
            k = k + 1
        Next
    End With
End Sub

' Closes the pads from First on.
Private Sub ClosePads(ByVal First As Long)
    Dim k As Long
    For k = First To mPads - 1
        MenuPad(k).Visible = False
        Set mPadOf(k) = Nothing
    Next
    If First < mPads Then mPads = First
End Sub

' The item at Y, and where it begins.
Private Function PadItemAt(ByVal Level As Long, ByVal Y As Single, ByRef Top As Long, ByRef Which As Long) As FormItem
    Dim c As FormItem
    Top = 1 + Dp(2): Which = 0
    For Each c In mPadOf(Level).Kids
        If Y >= Top And Y < Top + ItemHigh(c) Then Set PadItemAt = c: Exit Function
        Top = Top + ItemHigh(c): Which = Which + 1
    Next
    Which = -1
End Function

Private Sub MenuPad_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim t As Long, k As Long, it As FormItem
    On Error GoTo Fault
    If Index >= mPads Then Exit Sub
    Set it = PadItemAt(Index, Y, t, k)
    If k <> mPadHot(Index) Then mPadHot(Index) = k: DrawPad Index
    Exit Sub
Fault:
    Oops "MenuPad_MouseMove"
End Sub

Private Sub MenuPad_MouseUp(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim t As Long, k As Long, it As FormItem, was As FormItem
    On Error GoTo Fault
    If Index >= mPads Then Exit Sub
    Set it = PadItemAt(Index, Y, t, k)
    If it Is Nothing Then Exit Sub
    If mPads > Index + 1 Then Set was = mPadOf(Index + 1)
    ClosePads Index + 1
    MenuChosen it, MenuPad(Index).Left + MenuPad(Index).Width - Dp(3), MenuPad(Index).Top + t - Dp(3), Index + 1, Button, was
    Exit Sub
Fault:
    Oops "MenuPad_MouseUp"
End Sub

' ---------------------------------------------------------------- the keys

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim dx As Long, dy As Long, sx As Long, sy As Long
    On Error GoTo Fault
    If mDesign Is Nothing Then Exit Sub
    RaiseEvent KeyAsked(KeyCode, Shift)
    Select Case KeyCode
    Case 0
    Case vbKeyEscape
        If mPads > 0 Then
            ClosePads mPads - 1
        ElseIf mTabs Then
            TabOrder = False
        ElseIf mMode <> M_NONE Then
            StopMode
        ElseIf mTool <> "" Then
            UseTool "", False
            RaiseEvent ToolDone
        ElseIf mDesign.PickedCount > 0 Then
            mDesign.Pick mDesign.Lead.Parent
        End If
        KeyCode = 0
    Case vbKeyTab
        If (Shift And 6) = 0 Then mDesign.PickNext Shift = 1: KeyCode = 0
    Case vbKeyLeft, vbKeyRight, vbKeyUp, vbKeyDown
        dx = IIf(KeyCode = vbKeyLeft, -1, IIf(KeyCode = vbKeyRight, 1, 0)): dy = IIf(KeyCode = vbKeyUp, -1, IIf(KeyCode = vbKeyDown, 1, 0))
        KeyCode = 0
        If Shift = 0 Then mDesign.PickNext dx + dy < 0: Exit Sub
        sx = IIf(mDesign.ToGrid, mDesign.GridX, mDot): sy = IIf(mDesign.ToGrid, mDesign.GridY, mDot)
        If Shift = 2 And mDesign.PickedCount > 0 And Not mDesign.Locked And Not mDesign.MenuPicked Then
            If MayChange() Then mDesign.MoveBy dx * sx, dy * sy, "keys"
        ElseIf Shift = 1 And (mDesign.PickedCount = 0 Or Not mDesign.Locked) And Not mDesign.MenuPicked Then
            If MayChange() Then mDesign.SizeBy dx * sx, dy * sy, "keys"
        End If
    Case vbKeyReturn
        KeyCode = 0
        If mTabs Then TabOrder = False Else RaiseEvent Opened(mDesign.Lead)
    End Select
    Exit Sub
Fault:
    Oops "UserControl_KeyDown"
End Sub

Private Sub UserControl_KeyPress(KeyAscii As Integer)
    On Error GoTo Fault
    If KeyAscii >= 32 And Not mDesign Is Nothing Then RaiseEvent LetterAsked(ChrW$(KeyAscii))
    KeyAscii = 0
    Exit Sub
Fault:
    Oops "UserControl_KeyPress"
End Sub

Private Sub UserControl_EnterFocus()
    On Error GoTo Fault
    RaiseEvent Entered
    Exit Sub
Fault:
    Oops "UserControl_EnterFocus"
End Sub
