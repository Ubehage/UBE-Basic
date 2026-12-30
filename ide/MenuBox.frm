VERSION 5.00
Begin VB.Form MenuBox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Menu Editor"
   ClientHeight    =   6930
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7050
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6930
   ScaleWidth      =   7050
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox Lines 
      Height          =   3180
      IntegralHeight  =   0   'False
      Left            =   180
      TabIndex        =   23
      Top             =   3000
      Width           =   6690
   End
   Begin VB.CommandButton DeleteIt 
      Caption         =   "Dele&te"
      Height          =   390
      Left            =   5700
      TabIndex        =   22
      Top             =   2460
      Width           =   1170
   End
   Begin VB.CommandButton InsertIt 
      Caption         =   "&Insert"
      Height          =   390
      Left            =   4440
      TabIndex        =   21
      Top             =   2460
      Width           =   1170
   End
   Begin VB.CommandButton NextOne 
      Caption         =   "&Next"
      Default         =   -1  'True
      Height          =   390
      Left            =   3180
      TabIndex        =   20
      Top             =   2460
      Width           =   1170
   End
   Begin VB.CommandButton Arrow 
      Caption         =   "<"
      Height          =   390
      Index           =   0
      Left            =   180
      TabIndex        =   16
      ToolTipText     =   "Out of the submenu (Alt+Left)"
      Top             =   2460
      Width           =   480
   End
   Begin VB.CommandButton Arrow 
      Caption         =   "<"
      Height          =   390
      Index           =   1
      Left            =   720
      TabIndex        =   17
      ToolTipText     =   "Into a submenu (Alt+Right)"
      Top             =   2460
      Width           =   480
   End
   Begin VB.CommandButton Arrow 
      Caption         =   "<"
      Height          =   390
      Index           =   2
      Left            =   1260
      TabIndex        =   18
      ToolTipText     =   "Up (Alt+Up)"
      Top             =   2460
      Width           =   480
   End
   Begin VB.CommandButton Arrow 
      Caption         =   "<"
      Height          =   390
      Index           =   3
      Left            =   1800
      TabIndex        =   19
      ToolTipText     =   "Down (Alt+Down)"
      Top             =   2460
      Width           =   480
   End
   Begin VB.CheckBox Tick 
      Caption         =   "&WindowList"
      Height          =   300
      Index           =   3
      Left            =   5040
      TabIndex        =   15
      Top             =   1980
      Width           =   1800
   End
   Begin VB.CheckBox Tick 
      Caption         =   "&Visible"
      Height          =   300
      Index           =   2
      Left            =   3420
      TabIndex        =   14
      Top             =   1980
      Width           =   1500
   End
   Begin VB.CheckBox Tick 
      Caption         =   "&Enabled"
      Height          =   300
      Index           =   1
      Left            =   1800
      TabIndex        =   13
      Top             =   1980
      Width           =   1500
   End
   Begin VB.CheckBox Tick 
      Caption         =   "&Checked"
      Height          =   300
      Index           =   0
      Left            =   180
      TabIndex        =   12
      Top             =   1980
      Width           =   1500
   End
   Begin VB.ComboBox Sides 
      Height          =   315
      Left            =   4980
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1470
      Width           =   1890
   End
   Begin VB.TextBox HelpText 
      Height          =   315
      Left            =   1680
      TabIndex        =   9
      Top             =   1470
      Width           =   1050
   End
   Begin VB.ComboBox Keys 
      Height          =   315
      Left            =   4200
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   1050
      Width           =   2670
   End
   Begin VB.TextBox IndexText 
      Height          =   315
      Left            =   1680
      TabIndex        =   5
      Top             =   1050
      Width           =   1050
   End
   Begin VB.TextBox NameText 
      Height          =   315
      Left            =   1680
      TabIndex        =   3
      Top             =   600
      Width           =   5190
   End
   Begin VB.TextBox CaptionText 
      Height          =   315
      Left            =   1680
      TabIndex        =   1
      Top             =   180
      Width           =   5190
   End
   Begin VB.CommandButton LeaveIt 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   5490
      TabIndex        =   25
      Top             =   6360
      Width           =   1380
   End
   Begin VB.CommandButton TakeIt 
      Caption         =   "OK"
      Height          =   390
      Left            =   4020
      TabIndex        =   24
      Top             =   6360
      Width           =   1380
   End
   Begin VB.Label Label6 
      Caption         =   "Negotiate&Position:"
      Height          =   240
      Left            =   2940
      TabIndex        =   10
      Top             =   1515
      Width           =   2000
   End
   Begin VB.Label Label5 
      Caption         =   "&HelpContextID:"
      Height          =   240
      Left            =   180
      TabIndex        =   8
      Top             =   1515
      Width           =   1460
   End
   Begin VB.Label Label4 
      Caption         =   "&Shortcut:"
      Height          =   240
      Left            =   2940
      TabIndex        =   6
      Top             =   1095
      Width           =   1200
   End
   Begin VB.Label Label3 
      Caption         =   "Inde&x:"
      Height          =   240
      Left            =   180
      TabIndex        =   4
      Top             =   1095
      Width           =   1460
   End
   Begin VB.Label Label2 
      Caption         =   "Na&me:"
      Height          =   240
      Left            =   180
      TabIndex        =   2
      Top             =   645
      Width           =   1460
   End
   Begin VB.Label Label1 
      Caption         =   "Ca&ption:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   1460
   End
End
Attribute VB_Name = "MenuBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The menu editor (ide/DESIGN.md "The menu editor"). MenuPlan has the lines and the rules; this shows one of them in the fields.
Option Explicit

Private mMenus As MenuPlan
Private mAt As Long
Private mFilling As Boolean
Private mAuto As Boolean                    ' the name follows the caption: the line had none
Private mWrong As String, mWrongProp As String

Public Sub Edit(ByVal Plan As Designer)
    Dim w() As String, k As Long
    Dress Me
    Set mMenus = New MenuPlan
    mMenus.Take Plan
    If mMenus.Count = 0 Then mMenus.Insert 0, 0
    w = Split(AllKeys(), "|")
    For k = 0 To UBound(w): Keys.AddItem w(k): Next
    For k = 0 To 3: Sides.AddItem Choose(k + 1, "0 - None", "1 - Left", "2 - Middle", "3 - Right"): Next
    For k = 0 To 3: Arrow(k).Caption = ChrW$(8592 + Choose(k + 1, 0, 2, 1, 3)): Next
    FillLines
    ShowLine 0
    Show vbModal, MainWindow
End Sub

Private Function LineText(ByVal Index As Long) As String
    Dim s As String, k As Long
    For k = 1 To mMenus.Depth(Index): s = s & String$(4, ChrW$(183)): Next
    LineText = s & Replace(mMenus.Caption(Index), vbTab, "   ")
    If mMenus.Shown(Index, "Shortcut") <> "(None)" Then LineText = LineText & "     " & mMenus.Shown(Index, "Shortcut")
End Function

Private Sub FillLines()
    Dim k As Long, was As Boolean
    was = mFilling
    mFilling = True
    For k = 0 To mMenus.Count - 1
        If k < Lines.ListCount Then
            If Lines.List(k) <> LineText(k) Then Lines.List(k) = LineText(k)
        Else
            Lines.AddItem LineText(k)
        End If
    Next
    Do While Lines.ListCount > mMenus.Count
        Lines.RemoveItem Lines.ListCount - 1
    Loop
    mFilling = was
End Sub

Private Sub ShowLine(ByVal Index As Long)
    Dim k As Long
    mFilling = True
    mAt = Index
    Lines.ListIndex = Index
    CaptionText.Text = mMenus.Caption(Index)
    NameText.Text = mMenus.Item(Index).Name
    IndexText.Text = mMenus.Shown(Index, "Index")
    HelpText.Text = mMenus.Shown(Index, "HelpContextID")
    For k = 0 To Keys.ListCount - 1
        If Keys.List(k) = mMenus.Shown(Index, "Shortcut") Then Keys.ListIndex = k: Exit For
    Next
    Sides.ListIndex = Val(mMenus.Shown(Index, "NegotiatePosition"))
    For k = 0 To 3
        Tick(k).Value = IIf(mMenus.Flag(Index, TickName(k)), 1, 0)
    Next
    mAuto = (NameText.Text = "")
    mWrong = ""
    mFilling = False
    EnableArrows
End Sub

Private Function TickName(ByVal Index As Long) As String
    TickName = Choose(Index + 1, "Checked", "Enabled", "Visible", "WindowList")
End Function

Private Sub EnableArrows()
    Arrow(0).Enabled = mMenus.MayShift(mAt, -1): Arrow(1).Enabled = mMenus.MayShift(mAt, 1)
    Arrow(2).Enabled = mMenus.MayMove(mAt, -1): Arrow(3).Enabled = mMenus.MayMove(mAt, 1)
    DeleteIt.Enabled = mMenus.Count > 1 Or Not mMenus.IsEmpty1(0)
End Sub

' A field was changed.
Private Sub Take1(ByVal Prop As String, ByVal Text As String)
    Dim s As String
    If mFilling Then Exit Sub
    s = mMenus.Put(mAt, Prop, Text)
    If s <> "" Then
        mWrong = s: mWrongProp = Prop
    ElseIf mWrongProp = Prop Then
        mWrong = ""
    End If
    If Prop = "Caption" And mAuto Then mFilling = True: NameText.Text = mMenus.NameFor(mAt): mMenus.Put mAt, "(Name)", NameText.Text: mFilling = False
    If Prop = "Caption" Or Prop = "Shortcut" Then FillLines
    EnableArrows
End Sub

' False: a field has something that it cannot take; the user was told.
Private Function MayLeave() As Boolean
    If mWrong = "" Then MayLeave = True: Exit Function
    MsgBox mWrong, vbExclamation, Caption
    GoToField mWrongProp
End Function

Private Sub GoToField(ByVal Prop As String)
    Select Case Prop
    Case "(Name)": NameText.SetFocus
    Case "Index": IndexText.SetFocus
    Case "Shortcut": Keys.SetFocus
    Case "HelpContextID": HelpText.SetFocus
    Case "NegotiatePosition": Sides.SetFocus
    Case "Checked": Tick(0).SetFocus
    Case "Visible": Tick(2).SetFocus
    Case "WindowList": Tick(3).SetFocus
    Case Else: CaptionText.SetFocus
    End Select
End Sub

Private Sub PushArrow(ByVal Index As Long)
    If Not Arrow(Index).Enabled Then Exit Sub
    If Not MayLeave() Then Exit Sub
    If Index < 2 Then mMenus.Shift mAt, IIf(Index = 0, -1, 1) Else mAt = mMenus.MoveIt(mAt, IIf(Index = 2, -1, 1))
    If mAuto Then mMenus.Put mAt, "(Name)", mMenus.NameFor(mAt)
    Dim auto As Boolean
    auto = mAuto
    FillLines
    ShowLine mAt
    mAuto = auto
End Sub

Private Sub TakeIt_Click()
    Dim at As Long, p As String, s As String
    On Error GoTo Fault
    If Not MayLeave() Then Exit Sub
    s = mMenus.Problem(at, p)
    If s <> "" Then
        ShowLine at
        MsgBox s, vbExclamation, Caption
        GoToField p
        Exit Sub
    End If
    mMenus.Give
    Hide
    Exit Sub
Fault:
    Oops "MenuBox.TakeIt_Click"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "MenuBox.LeaveIt_Click"
End Sub

' The next line; behind the last one a new one.
Private Sub NextOne_Click()
    On Error GoTo Fault
    If Not MayLeave() Then Exit Sub
    If mAt = mMenus.Count - 1 Then
        If Not mMenus.IsEmpty1(mAt) Then mMenus.Insert mMenus.Count, mMenus.Depth(mAt): FillLines: ShowLine mAt + 1
    Else
        ShowLine mAt + 1
    End If
    CaptionText.SetFocus
    Exit Sub
Fault:
    Oops "MenuBox.NextOne_Click"
End Sub

Private Sub InsertIt_Click()
    On Error GoTo Fault
    If Not MayLeave() Then Exit Sub
    mMenus.Insert mAt, mMenus.Depth(mAt)
    FillLines
    ShowLine mAt
    CaptionText.SetFocus
    Exit Sub
Fault:
    Oops "MenuBox.InsertIt_Click"
End Sub

Private Sub DeleteIt_Click()
    On Error GoTo Fault
    mMenus.Delete mAt
    If mMenus.Count = 0 Then mMenus.Insert 0, 0
    FillLines
    ShowLine IIf(mAt < mMenus.Count, mAt, mMenus.Count - 1)
    CaptionText.SetFocus
    Exit Sub
Fault:
    Oops "MenuBox.DeleteIt_Click"
End Sub

Private Sub Arrow_Click(Index As Integer)
    On Error GoTo Fault
    PushArrow Index
    Exit Sub
Fault:
    Oops "MenuBox.Arrow_Click"
End Sub

Private Sub Lines_Click()
    Dim k As Long
    On Error GoTo Fault
    If mFilling Then Exit Sub
    k = Lines.ListIndex
    If k = mAt Or k < 0 Then Exit Sub
    If MayLeave() Then ShowLine k Else mFilling = True: Lines.ListIndex = mAt: mFilling = False
    Exit Sub
Fault:
    mFilling = False
    Oops "MenuBox.Lines_Click"
End Sub

Private Sub CaptionText_Change()
    On Error GoTo Fault
    Take1 "Caption", CaptionText.Text
    Exit Sub
Fault:
    Oops "MenuBox.CaptionText_Change"
End Sub

Private Sub NameText_Change()
    On Error GoTo Fault
    If Not mFilling Then mAuto = (NameText.Text = "")
    Take1 "(Name)", NameText.Text
    Exit Sub
Fault:
    Oops "MenuBox.NameText_Change"
End Sub

Private Sub NameText_GotFocus()
    On Error GoTo Fault
    NameText.SelStart = 0: NameText.SelLength = Len(NameText.Text)
    Exit Sub
Fault:
    Oops "MenuBox.NameText_GotFocus"
End Sub

Private Sub IndexText_Change()
    On Error GoTo Fault
    Take1 "Index", IndexText.Text
    Exit Sub
Fault:
    Oops "MenuBox.IndexText_Change"
End Sub

Private Sub HelpText_Change()
    On Error GoTo Fault
    Take1 "HelpContextID", IIf(HelpText.Text = "", "0", HelpText.Text)
    Exit Sub
Fault:
    Oops "MenuBox.HelpText_Change"
End Sub

Private Sub Keys_Click()
    On Error GoTo Fault
    Take1 "Shortcut", Keys.Text
    Exit Sub
Fault:
    Oops "MenuBox.Keys_Click"
End Sub

Private Sub Sides_Click()
    On Error GoTo Fault
    Take1 "NegotiatePosition", Sides.Text
    Exit Sub
Fault:
    Oops "MenuBox.Sides_Click"
End Sub

Private Sub Tick_Click(Index As Integer)
    On Error GoTo Fault
    Take1 TickName(Index), IIf(Tick(Index).Value = 1, "True", "False")
    Exit Sub
Fault:
    Oops "MenuBox.Tick_Click"
End Sub

' Ctrl, Shift or an F key pressed in the list of shortcuts: chooses just that.
Private Sub Keys_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim s As String, k As Long
    On Error GoTo Fault
    If Shift = 2 And KeyCode >= vbKeyA And KeyCode <= vbKeyZ Then s = "Ctrl+" & Chr$(KeyCode)
    If Shift < 4 And KeyCode >= vbKeyF1 And KeyCode <= vbKeyF12 And (Shift > 0 Or KeyCode <> vbKeyF4) Then s = Choose(Shift + 1, "", "Shift+", "Ctrl+", "Shift+Ctrl+") & "F" & (KeyCode - vbKeyF1 + 1)
    If s = "" Then Exit Sub
    KeyCode = 0
    For k = 0 To Keys.ListCount - 1
        If Keys.List(k) = s Then Keys.ListIndex = k: Take1 "Shortcut", s
    Next
    Exit Sub
Fault:
    Oops "MenuBox.Keys_KeyDown"
End Sub

' Alt and an arrow key: the four buttons.
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Fault
    If Shift <> 4 Then Exit Sub
    Select Case KeyCode
    Case vbKeyLeft: PushArrow 0
    Case vbKeyRight: PushArrow 1
    Case vbKeyUp: PushArrow 2
    Case vbKeyDown: PushArrow 3
    Case Else: Exit Sub
    End Select
    KeyCode = 0
    Exit Sub
Fault:
    Oops "MenuBox.Form_KeyDown"
End Sub
