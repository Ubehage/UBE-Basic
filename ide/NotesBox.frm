VERSION 5.00
Begin VB.Form NotesBox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Procedure Attributes"
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6720
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   6720
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label1 
      Caption         =   "&Name:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   195
      Width           =   1200
   End
   Begin VB.ComboBox Names 
      Height          =   315
      Left            =   1440
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   150
      Width           =   5100
   End
   Begin VB.Label Label2 
      Caption         =   "&Description:"
      Height          =   240
      Left            =   180
      TabIndex        =   2
      Top             =   600
      Width           =   1200
   End
   Begin VB.TextBox About 
      Height          =   690
      Left            =   180
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   855
      Width           =   6360
   End
   Begin VB.Label Label3 
      Caption         =   "Project Help File:"
      Height          =   240
      Left            =   180
      TabIndex        =   4
      Top             =   1665
      Width           =   1500
   End
   Begin VB.Label HelpFile 
      Height          =   240
      Left            =   180
      TabIndex        =   5
      Top             =   1920
      Width           =   2700
   End
   Begin VB.Label Label4 
      Caption         =   "&Help Context ID:"
      Height          =   240
      Left            =   3120
      TabIndex        =   6
      Top             =   1665
      Width           =   3420
   End
   Begin VB.TextBox HelpId 
      Height          =   315
      Left            =   3120
      TabIndex        =   7
      Top             =   1905
      Width           =   3420
   End
   Begin VB.CommandButton TakeIt 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   2580
      TabIndex        =   8
      Top             =   6030
      Width           =   1260
   End
   Begin VB.CommandButton LeaveIt 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   3930
      TabIndex        =   9
      Top             =   6030
      Width           =   1260
   End
   Begin VB.CommandButton PutIt 
      Caption         =   "&Apply"
      Height          =   390
      Left            =   5280
      TabIndex        =   10
      Top             =   6030
      Width           =   1260
   End
   Begin VB.CommandButton More 
      Caption         =   "Ad&vanced >>"
      Height          =   390
      Left            =   180
      TabIndex        =   11
      Top             =   6030
      Width           =   1380
   End
   Begin VB.Label Label5 
      Caption         =   "Procedure &ID:"
      Height          =   240
      Left            =   180
      TabIndex        =   12
      Top             =   2445
      Width           =   1500
   End
   Begin VB.ComboBox Ids 
      Height          =   315
      Left            =   180
      TabIndex        =   13
      Top             =   2700
      Width           =   1980
   End
   Begin VB.Label Label6 
      Caption         =   "&Page in Property Browser:"
      Height          =   240
      Left            =   2310
      TabIndex        =   14
      Top             =   2445
      Width           =   2160
   End
   Begin VB.ComboBox PageList 
      Height          =   315
      Left            =   2310
      Style           =   2  'Dropdown List
      TabIndex        =   15
      Top             =   2700
      Width           =   2160
   End
   Begin VB.Label Label7 
      Caption         =   "Property Categor&y:"
      Height          =   240
      Left            =   4620
      TabIndex        =   16
      Top             =   2445
      Width           =   1920
   End
   Begin VB.ComboBox Groups 
      Height          =   315
      Left            =   4620
      TabIndex        =   17
      Top             =   2700
      Width           =   1920
   End
   Begin VB.Frame Frame1 
      Caption         =   "Attributes"
      Height          =   1020
      Left            =   180
      TabIndex        =   18
      Top             =   3180
      Width           =   6360
      Begin VB.CheckBox Hidden 
         Caption         =   "Hide this &member"
         Height          =   270
         Left            =   150
         TabIndex        =   19
         Top             =   285
         Width           =   2760
      End
      Begin VB.CheckBox IsMain 
         Caption         =   "&User Interface Default"
         Height          =   270
         Left            =   150
         TabIndex        =   20
         Top             =   615
         Width           =   2760
      End
      Begin VB.CheckBox NoBrowse 
         Caption         =   "Don't show in Property &Browser"
         Height          =   270
         Left            =   3000
         TabIndex        =   21
         Top             =   285
         Width           =   3240
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Data Binding"
      Height          =   1530
      Left            =   180
      TabIndex        =   22
      Top             =   4320
      Width           =   6360
      Begin VB.CheckBox Binds 
         Caption         =   "P&roperty is data bound"
         Height          =   270
         Left            =   150
         TabIndex        =   23
         Top             =   285
         Width           =   6000
      End
      Begin VB.CheckBox BindTo 
         Caption         =   "This property binds to DataField"
         Height          =   270
         Index           =   0
         Left            =   420
         TabIndex        =   24
         Top             =   570
         Width           =   5700
      End
      Begin VB.CheckBox BindTo 
         Caption         =   "Update immediate"
         Height          =   270
         Index           =   1
         Left            =   420
         TabIndex        =   25
         Top             =   840
         Width           =   2800
      End
      Begin VB.CheckBox BindTo 
         Caption         =   "Property will call CanPropertyChange before changing"
         Height          =   270
         Index           =   2
         Left            =   420
         TabIndex        =   26
         Top             =   1110
         Width           =   5700
      End
      Begin VB.CheckBox BindTo 
         Caption         =   "Show in DataBindings collection"
         Height          =   270
         Index           =   3
         Left            =   3300
         TabIndex        =   27
         Top             =   840
         Width           =   3000
      End
   End
End
Attribute VB_Name = "NotesBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Tools > Procedure Attributes: what a module tells the users of its public members, as VB6's dialog has it. ProcNotes reads and writes the lines.
Option Explicit

Private Const NONE As String = "(None)"
' (their numbers are the ones that every program knows such members by)
Private Const ID_LIST As String = "(Default)=0|(Enumerator)=-4|AboutBox=-552|Appearance=-520|AutoSize=-500|BackColor=-501|BackStyle=-502|BorderColor=-503|BorderStyle=-504|BorderWidth=-505|Caption=-518|Click=-600|DblClick=-601|DoClick=-551|" & _
    "DrawMode=-507|DrawStyle=-508|DrawWidth=-509|Enabled=-514|FillColor=-510|FillStyle=-511|Font=-512|ForeColor=-513|hWnd=-515|KeyDown=-602|KeyPress=-603|KeyUp=-604|MouseDown=-605|" & _
    "MouseIcon=-522|MouseMove=-606|MousePointer=-521|MouseUp=-607|Picture=-523|ReadyState=-525|Refresh=-550|RightToLeft=-611|TabStop=-516|Text=-517|Valid=-524"
Private Const GROUPS_VB As String = "Appearance|Behavior|Data|DDE|Font|List|Misc|Position|Scale|Text"
Private mNotes As ProcNotes, mBuffer As TextBuffer
Private mNow As Long                      ' the member that is shown, or -1
Private mFills As Boolean
Private mDone As Boolean                  ' something was written

' Member: the one to begin with. PagesOf: the property pages of the project with | between them. True: the text was changed.
Public Function Edit(ByVal Buffer As TextBuffer, ByVal Member As String, ByVal PagesOf As String, ByVal File As String) As Boolean
    Dim k As Long, s As Variant
    mDone = False: mNow = -1
    Set mBuffer = Buffer
    Set mNotes = New ProcNotes
    mNotes.Load Buffer
    If mNotes.Count = 0 Then MsgBox "This module has no public procedure, variable or event.", vbInformation, IDE_NAME: Exit Function
    Dress Me
    HelpFile.Caption = File
    For k = 0 To mNotes.Count - 1
        Names.AddItem mNotes.Name(k)
        Names.ItemData(Names.NewIndex) = k
    Next
    Ids.AddItem NONE
    For Each s In Split(ID_LIST, "|"): Ids.AddItem Left$(s, InStr(s, "=") - 1): Next
    PageList.AddItem NONE
    For Each s In Split("StandardColor|StandardDataFormat|StandardFont|StandardPicture" & PagesOf, "|"): PageList.AddItem s: Next
    Groups.AddItem NONE
    For Each s In Split(GROUPS_VB, "|"): Groups.AddItem s: Next
    PutHigh False
    k = mNotes.Find(Member)
    If k < 0 Then k = 0
    Names.ListIndex = k
    Show vbModal, MainWindow
    Edit = mDone
End Function

Private Sub PutHigh(ByVal All As Boolean)
    Dim c As Control, y As Single
    y = IIf(All, Frame2.Top + Frame2.Height, HelpId.Top + HelpId.Height) + 180
    TakeIt.Top = y: LeaveIt.Top = y: PutIt.Top = y: More.Top = y
    Height = Height - ScaleHeight + y + TakeIt.Height + 180
    More.Caption = IIf(All, "Ad&vanced <<", "Ad&vanced >>")
    ' (what is not seen is not reached by Tab)
    For Each c In Controls
        If c.Container Is Me And c.Top > HelpId.Top + HelpId.Height And Not TypeOf c Is CommandButton Then c.Visible = All
    Next
End Sub

Private Function IdName(ByVal Id As String) As String
    Dim s As Variant
    If Id = "" Then IdName = NONE: Exit Function
    IdName = Id
    For Each s In Split(ID_LIST, "|")
        If Mid$(s, InStr(s, "=") + 1) = Id Then IdName = Left$(s, InStr(s, "=") - 1)
    Next
End Function

' False: Text is neither one of the names nor a number.
Private Function IdFrom(ByVal Text As String, ByRef Id As String) As Boolean
    Dim s As Variant
    Text = Trim$(Text)
    IdFrom = True
    Id = ""
    If Text = "" Or LCase$(Text) = LCase$(NONE) Then Exit Function
    For Each s In Split(ID_LIST, "|")
        If LCase$(Left$(s, InStr(s, "=") - 1)) = LCase$(Text) Then Id = Mid$(s, InStr(s, "=") + 1): Exit Function
    Next
    IdFrom = IsWhole(Text)
    If IdFrom Then Id = CStr(CLng(Text))
End Function

Private Function IsWhole(ByVal Text As String) As Boolean
    Dim k As Long
    k = IIf(Left$(Text, 1) = "-", 2, 1)
    If Len(Text) < k Or Len(Text) > 10 Then Exit Function
    For k = k To Len(Text)
        If InStr("0123456789", Mid$(Text, k, 1)) = 0 Then Exit Function
    Next
    IsWhole = Abs(CDbl(Text)) <= 2147483647#
End Function

Private Sub Fill()
    Dim f As Long, isProp As Boolean, isEvent As Boolean, k As Long
    mFills = True
    f = mNotes.Flags(mNow): isProp = mNotes.IsProperty(mNow): isEvent = mNotes.Kind(mNow) = "event"
    About.Text = mNotes.Description(mNow)
    HelpId.Text = IIf(mNotes.HelpId(mNow) = "", "0", mNotes.HelpId(mNow))
    Ids.Text = IdName(mNotes.Id(mNow))
    k = -1
    Dim i As Long
    For i = 0 To PageList.ListCount - 1
        If StrComp(PageList.List(i), IIf(mNotes.Page(mNow) = "", NONE, mNotes.Page(mNow)), vbTextCompare) = 0 Then k = i
    Next
    If k < 0 Then PageList.AddItem mNotes.Page(mNow): k = PageList.NewIndex
    PageList.ListIndex = k
    Groups.Text = IIf(mNotes.Category(mNow) = "", NONE, mNotes.Category(mNow))
    PageList.Enabled = isProp: Groups.Enabled = isProp
    Label6.Enabled = isProp: Label7.Enabled = isProp
    PutBox Hidden, f And nfHidden, True
    PutBox IsMain, f And nfUIDefault, isProp Or isEvent
    PutBox NoBrowse, f And nfNonBrowsable, isProp
    PutBox Binds, f And nfBindable, isProp
    PutBox BindTo(0), f And nfDefaultBind, isProp
    PutBox BindTo(1), f And nfImmediate, isProp
    PutBox BindTo(2), f And nfRequestEdit, isProp
    PutBox BindTo(3), f And nfDisplayBind, isProp
    SeeBinds
    PutIt.Enabled = False
    mFills = False
End Sub

Private Sub PutBox(ByVal Box As CheckBox, ByVal Bits As Long, ByVal May As Boolean)
    Box.Value = IIf(Bits <> 0, vbChecked, vbUnchecked)
    Box.Enabled = May
End Sub

Private Sub SeeBinds()
    Dim k As Long
    For k = 0 To 3
        BindTo(k).Enabled = Binds.Enabled And Binds.Value = vbChecked
    Next
End Sub

' What the boxes say goes to the member. False: something is wrong, and the user has read it.
Private Function Keep() As Boolean
    Dim id As String, f As Long, s As String, known As Long
    If mNow < 0 Then Keep = True: Exit Function
    s = Trim$(HelpId.Text)
    If s = "" Then s = "0"
    If Not IsWhole(s) Then MsgBox "The help context ID must be a whole number.", vbExclamation, IDE_NAME: HelpId.SetFocus: Exit Function
    If Not IdFrom(Ids.Text, id) Then MsgBox "'" & Ids.Text & "' is not a procedure ID.", vbExclamation, IDE_NAME: Exit Function
    If InStr(Groups.Text, ";") > 0 Then MsgBox "A category cannot have a semicolon.", vbExclamation, IDE_NAME: Exit Function
    mNotes.Description(mNow) = About.Text
    mNotes.HelpId(mNow) = CStr(CLng(s))
    mNotes.Id(mNow) = id
    s = Trim$(Groups.Text)
    If LCase$(s) = LCase$(NONE) Then s = ""
    mNotes.PutPage mNow, IIf(PageList.Text = NONE, "", PageList.Text), s
    known = nfHidden Or nfUIDefault Or nfNonBrowsable Or nfBindable Or nfDefaultBind Or nfImmediate Or nfRequestEdit Or nfDisplayBind
    f = mNotes.Flags(mNow) And Not known
    If Hidden.Value = vbChecked Then f = f Or nfHidden
    If IsMain.Value = vbChecked Then f = f Or nfUIDefault
    If NoBrowse.Value = vbChecked Then f = f Or nfNonBrowsable
    If Binds.Value = vbChecked Then
        f = f Or nfBindable
        If BindTo(0).Value = vbChecked Then f = f Or nfDefaultBind
        If BindTo(1).Value = vbChecked Then f = f Or nfImmediate
        If BindTo(2).Value = vbChecked Then f = f Or nfRequestEdit
        If BindTo(3).Value = vbChecked Then f = f Or nfDisplayBind
    End If
    mNotes.Flags(mNow) = f
    Keep = True
End Function

Private Function Write1() As Boolean
    If Not Keep() Then Exit Function
    If mNotes.Changed Then mNotes.Apply: mDone = True
    PutIt.Enabled = False
    Write1 = True
End Function

Private Sub Touched()
    If Not mFills Then PutIt.Enabled = True
End Sub

Private Sub Names_Click()
    On Error GoTo Fault
    If mFills Or Names.ListIndex < 0 Then Exit Sub
    If Names.ItemData(Names.ListIndex) = mNow Then Exit Sub
    If Not Keep() Then
        mFills = True: Names.ListIndex = mNow: mFills = False
        Exit Sub
    End If
    mNow = Names.ItemData(Names.ListIndex)
    Fill
    PutIt.Enabled = mNotes.Changed
    Exit Sub
Fault:
    Oops "Names_Click"
End Sub

Private Sub About_Change(): Touched: End Sub
Private Sub HelpId_Change(): Touched: End Sub
Private Sub Ids_Change(): Touched: End Sub
Private Sub Ids_Click(): Touched: End Sub
Private Sub PageList_Click(): Touched: End Sub
Private Sub Groups_Change(): Touched: End Sub
Private Sub Groups_Click(): Touched: End Sub
Private Sub Hidden_Click(): Touched: End Sub
Private Sub IsMain_Click(): Touched: End Sub
Private Sub NoBrowse_Click(): Touched: End Sub
Private Sub Binds_Click(): SeeBinds: Touched: End Sub
Private Sub BindTo_Click(Index As Integer): Touched: End Sub

Private Sub More_Click()
    On Error GoTo Fault
    PutHigh Not Frame2.Visible
    Exit Sub
Fault:
    Oops "More_Click"
End Sub

Private Sub PutIt_Click()
    On Error GoTo Fault
    If Write1() Then
    End If
    Exit Sub
Fault:
    Oops "PutIt_Click"
End Sub

Private Sub TakeIt_Click()
    On Error GoTo Fault
    If Write1() Then Me.Hide
    Exit Sub
Fault:
    Oops "TakeIt_Click"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Me.Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub
