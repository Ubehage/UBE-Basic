VERSION 5.00
Begin VB.Form ProjectBox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Project Properties"
   ClientHeight    =   6480
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7500
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6480
   ScaleWidth      =   7500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin UBEIde.TabRow Pages 
      Height          =   390
      Left            =   0
      TabIndex        =   99
      TabStop         =   0   'False
      Top             =   0
      Width           =   7500
   End
   Begin VB.Frame Page 
      BorderStyle     =   0  'None
      Height          =   5340
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   480
      Width           =   7500
      Begin VB.Label Label1 
         Caption         =   "Project &Type:"
         Height          =   240
         Left            =   180
         TabIndex        =   1
         Top             =   90
         Width           =   2250
      End
      Begin VB.ComboBox TypeList 
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   360
         Width           =   3450
      End
      Begin VB.Label Label2 
         Caption         =   "&Startup Object:"
         Height          =   240
         Left            =   3870
         TabIndex        =   3
         Top             =   90
         Width           =   2250
      End
      Begin VB.ComboBox StartList 
         Left            =   3870
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   360
         Width           =   3450
      End
      Begin VB.Label Label3 
         Caption         =   "Project &Name:"
         Height          =   240
         Left            =   180
         TabIndex        =   5
         Top             =   840
         Width           =   2250
      End
      Begin VB.TextBox NameText 
         Height          =   345
         Left            =   180
         TabIndex        =   6
         Top             =   1110
         Width           =   3450
      End
      Begin VB.Label Label4 
         Caption         =   "Project &Help Context ID:"
         Height          =   240
         Left            =   3870
         TabIndex        =   7
         Top             =   840
         Width           =   3000
      End
      Begin VB.TextBox HelpIdText 
         Height          =   345
         Left            =   3870
         TabIndex        =   8
         Top             =   1110
         Width           =   3450
      End
      Begin VB.Label Label5 
         Caption         =   "Help &File Name:"
         Height          =   240
         Left            =   180
         TabIndex        =   9
         Top             =   1590
         Width           =   2250
      End
      Begin VB.TextBox HelpText 
         Height          =   345
         Left            =   180
         TabIndex        =   10
         Top             =   1860
         Width           =   7140
      End
      Begin VB.Label Label6 
         Caption         =   "Project &Description:"
         Height          =   240
         Left            =   180
         TabIndex        =   11
         Top             =   2340
         Width           =   3000
      End
      Begin VB.TextBox AboutText 
         Height          =   345
         Left            =   180
         TabIndex        =   12
         Top             =   2610
         Width           =   7140
      End
      Begin VB.Label Label7 
         Caption         =   "Standard &Library (a folder with a copy of std-lib; empty: UBE's own):"
         Height          =   240
         Left            =   180
         TabIndex        =   13
         Top             =   3090
         Width           =   7000
      End
      Begin VB.TextBox LibraryText 
         Height          =   345
         Left            =   180
         TabIndex        =   14
         Top             =   3360
         Width           =   7140
      End
      Begin VB.CheckBox IsConsole 
         Caption         =   "Console &Program (UBE)"
         Height          =   270
         Left            =   180
         TabIndex        =   15
         Top             =   3960
         Width           =   3600
      End
      Begin VB.CommandButton LookButton 
         Caption         =   "Look and &Manifest (UBE)..."
         Height          =   390
         Left            =   3870
         TabIndex        =   98
         Top             =   3960
         Width           =   3450
      End
      Begin VB.CheckBox IsQuiet 
         Caption         =   "&Unattended Execution"
         Height          =   270
         Left            =   180
         TabIndex        =   16
         Top             =   4380
         Width           =   3600
      End
      Begin VB.CheckBox IsLicensed 
         Caption         =   "&Require License Key"
         Height          =   270
         Left            =   3870
         TabIndex        =   99
         Top             =   4380
         Width           =   3450
      End
      Begin VB.Frame ThreadFrame 
         Caption         =   "Threading Model"
         Height          =   630
         Left            =   180
         TabIndex        =   100
         Top             =   4680
         Width           =   7140
         Begin VB.OptionButton ThreadWay 
            Caption         =   "Thread per Ob&ject"
            Height          =   270
            Index           =   0
            Left            =   150
            TabIndex        =   101
            Top             =   270
            Width           =   2400
         End
         Begin VB.OptionButton ThreadWay 
            Caption         =   "Thread P&ool"
            Height          =   270
            Index           =   1
            Left            =   2700
            TabIndex        =   102
            Top             =   270
            Width           =   1500
         End
         Begin VB.TextBox ThreadText 
            Height          =   300
            Left            =   4260
            TabIndex        =   103
            Top             =   240
            Width           =   750
         End
         Begin VB.Label ThreadLabel 
            Caption         =   "threads"
            Height          =   240
            Left            =   5130
            TabIndex        =   104
            Top             =   285
            Width           =   1500
         End
      End
   End
   Begin VB.Frame Page 
      BorderStyle     =   0  'None
      Height          =   5340
      Index           =   1
      Left            =   0
      TabIndex        =   17
      Top             =   480
      Visible         =   0   'False
      Width           =   7500
      Begin VB.Frame Frame1 
         Caption         =   "Version Number"
         Height          =   1290
         Left            =   180
         TabIndex        =   18
         Top             =   60
         Width           =   3450
         Begin VB.Label Label8 
            Caption         =   "&Major:"
            Height          =   240
            Left            =   150
            TabIndex        =   19
            Top             =   300
            Width           =   1000
         End
         Begin VB.TextBox MajorText 
            Height          =   345
            Left            =   150
            TabIndex        =   20
            Top             =   540
            Width           =   930
         End
         Begin VB.Label Label9 
            Caption         =   "M&inor:"
            Height          =   240
            Left            =   1230
            TabIndex        =   21
            Top             =   300
            Width           =   1000
         End
         Begin VB.TextBox MinorText 
            Height          =   345
            Left            =   1230
            TabIndex        =   22
            Top             =   540
            Width           =   930
         End
         Begin VB.Label Label10 
            Caption         =   "&Revision:"
            Height          =   240
            Left            =   2310
            TabIndex        =   23
            Top             =   300
            Width           =   1000
         End
         Begin VB.TextBox RevText 
            Height          =   345
            Left            =   2310
            TabIndex        =   24
            Top             =   540
            Width           =   930
         End
         Begin VB.CheckBox UpEach 
            Caption         =   "A&uto Increment"
            Height          =   270
            Left            =   150
            TabIndex        =   25
            Top             =   960
            Width           =   3000
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Application"
         Height          =   1290
         Left            =   3870
         TabIndex        =   26
         Top             =   60
         Width           =   3450
         Begin VB.Label Label11 
            Caption         =   "&Title:"
            Height          =   240
            Left            =   150
            TabIndex        =   27
            Top             =   330
            Width           =   700
         End
         Begin VB.TextBox TitleText 
            Height          =   345
            Left            =   870
            TabIndex        =   28
            Top             =   270
            Width           =   2430
         End
         Begin VB.Label Label12 
            Caption         =   "Ic&on:"
            Height          =   240
            Left            =   150
            TabIndex        =   29
            Top             =   810
            Width           =   700
         End
         Begin VB.ComboBox IconList 
            Left            =   870
            Style           =   2  'Dropdown List
            TabIndex        =   30
            Top             =   750
            Width           =   2430
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Version Information"
         Height          =   1800
         Left            =   180
         TabIndex        =   31
         Top             =   1470
         Width           =   7140
         Begin VB.Label Label13 
            Caption         =   "T&ype:"
            Height          =   240
            Left            =   150
            TabIndex        =   32
            Top             =   270
            Width           =   1500
         End
         Begin VB.ListBox InfoList 
            Height          =   1230
            IntegralHeight  =   0   'False
            Left            =   150
            TabIndex        =   33
            Top             =   510
            Width           =   2700
         End
         Begin VB.Label Label14 
            Caption         =   "&Value:"
            Height          =   240
            Left            =   3000
            TabIndex        =   34
            Top             =   270
            Width           =   1500
         End
         Begin VB.TextBox InfoText 
            Height          =   1230
            Left            =   3000
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   35
            Top             =   510
            Width           =   3990
         End
      End
      Begin VB.Label Label15 
         Caption         =   "Program File Nam&e:"
         Height          =   240
         Left            =   180
         TabIndex        =   36
         Top             =   3390
         Width           =   3000
      End
      Begin VB.TextBox FileText 
         Height          =   345
         Left            =   180
         TabIndex        =   37
         Top             =   3660
         Width           =   7140
      End
      Begin VB.Label Label16 
         Caption         =   "&Command Line Arguments (while debugging):"
         Height          =   240
         Left            =   180
         TabIndex        =   38
         Top             =   4080
         Width           =   5000
      End
      Begin VB.TextBox LineText 
         Height          =   345
         Left            =   180
         TabIndex        =   39
         Top             =   4350
         Width           =   7140
      End
      Begin VB.Label Label17 
         Caption         =   "Conditional Compilation Ar&guments (A = 1 : B = 2):"
         Height          =   240
         Left            =   180
         TabIndex        =   40
         Top             =   4740
         Width           =   5000
      End
      Begin VB.TextBox CondText 
         Height          =   345
         Left            =   180
         TabIndex        =   41
         Top             =   4995
         Width           =   7140
      End
   End
   Begin VB.CommandButton TakeIt 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   4440
      TabIndex        =   42
      Top             =   5955
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   5940
      TabIndex        =   43
      Top             =   5955
      Width           =   1380
   End
End
Attribute VB_Name = "ProjectBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTaken As Boolean
Private mInfo(0 To 5) As String         ' the Version Information, in the order of InfoList
Private mFilling As Boolean
Private mPlan As ManifestPlan           ' the lines of the manifest, as they stand here
Private mProject As ProjectDoc

Private Function InfoKey(ByVal Index As Long) As String
    InfoKey = Split("VersionComments|VersionCompanyName|VersionFileDescription|VersionLegalCopyright|VersionLegalTrademarks|VersionProductName", "|")(Index)
End Function

Private Sub ShowPage(ByVal Index As Long)
    Page(Index).Visible = True
    Page(1 - Index).Visible = False
    Pages.Chosen = Index
    Pages.Draw
End Sub

Private Sub Pages_Picked(ByVal Index As Long)
    On Error GoTo Fault
    ShowPage Index
    Exit Sub
Fault:
    Oops "Pages_Picked"
End Sub

' The threads belong to an ActiveX EXE, the license key to ActiveX controls; the lines of other projects are kept as they are.
Private Sub ShowForType()
    Dim on1 As Boolean
    on1 = (TypeList.ListIndex = 1)
    ThreadWay(0).Enabled = on1: ThreadWay(1).Enabled = on1
    ThreadText.Enabled = on1 And ThreadWay(1).Value
    ThreadLabel.Enabled = ThreadText.Enabled
    IsLicensed.Enabled = (TypeList.ListIndex = 3)
End Sub

Private Sub TypeList_Click()
    On Error GoTo Fault
    ShowForType
    Exit Sub
Fault:
    Oops "TypeList_Click"
End Sub

Private Sub ThreadWay_Click(Index As Integer)
    On Error GoTo Fault
    ShowForType
    Exit Sub
Fault:
    Oops "ThreadWay_Click"
End Sub

' Ctrl+Tab, as in every window with tabs.
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Fault
    If KeyCode = vbKeyTab And (Shift And vbCtrlMask) <> 0 Then
        KeyCode = 0
        ShowPage 1 - Pages.Chosen
        If Pages.Chosen = 0 Then TypeList.SetFocus Else MajorText.SetFocus
    End If
    Exit Sub
Fault:
    Oops "Form_KeyDown"
End Sub

Private Sub InfoList_Click()
    On Error GoTo Fault
    mFilling = True
    InfoText.Text = mInfo(InfoList.ListIndex)
    mFilling = False
    Exit Sub
Fault:
    Oops "InfoList_Click"
End Sub

Private Sub InfoText_Change()
    On Error GoTo Fault
    If Not mFilling Then mInfo(InfoList.ListIndex) = Trim$(Replace(InfoText.Text, vbCrLf, " "))
    Exit Sub
Fault:
    Oops "InfoText_Change"
End Sub

' An empty value has no line.
Private Sub PutOrDrop(ByVal Project As ProjectDoc, ByVal Key As String, ByVal Value As String)
    If Value = "" Then Project.RemoveSetting Key Else Project.PutSetting Key, Value, True
End Sub

' Shows the settings and changes those that the user changes. False: nothing was changed.
Public Function Ask(ByVal Project As ProjectDoc) As Boolean
    Dim d As ModuleDoc, k As Long, s As String, kinds() As String, was As Boolean
    mTaken = False                            ' (a form keeps its variables when it is unloaded)
    If Project Is Nothing Then Exit Function
    Dress Me
    Caption = Project.Name & " - " & Caption
    Pages.CanClose = False: Pages.Count = 2: Pages.SetTab 0, "General", False: Pages.SetTab 1, "Make", False: Pages.Active = True
    ShowPage 0
    kinds = Split("Exe|OleExe|OleDll|Control", "|")
    TypeList.AddItem "Standard EXE": TypeList.AddItem "ActiveX EXE": TypeList.AddItem "ActiveX DLL": TypeList.AddItem "ActiveX Control"
    For k = 0 To 3
        If LCase$(kinds(k)) = LCase$(Project.Setting("Type")) Then TypeList.ListIndex = k
    Next
    StartList.AddItem "(None)": StartList.AddItem "Sub Main"
    IconList.AddItem ""
    For Each d In Project.Docs
        If d.Kind = "form" Then IconList.AddItem d.Name
    Next
    PickIn StartList, Project.Setting("Startup")
    PickIn IconList, Project.Setting("IconForm")
    NameText.Text = Project.Name: FileText.Text = Project.Setting("ExeName32"): AboutText.Text = Project.Setting("Description"): TitleText.Text = Project.Setting("Title")
    LineText.Text = Project.Setting("Command32"): CondText.Text = Project.Setting("CondComp")
    MajorText.Text = Project.Setting("MajorVer", "1"): MinorText.Text = Project.Setting("MinorVer", "0"): RevText.Text = Project.Setting("RevisionVer", "0")
    UpEach.Value = Abs(Val(Project.Setting("AutoIncrementVer")) <> 0)
    IsConsole.Value = Abs(LCase$(Project.Setting("Console")) = "yes")
    HelpText.Text = Project.Setting("HelpFile"): HelpIdText.Text = Project.Setting("HelpContextID", "0"): LibraryText.Text = Project.Setting("Library")
    Set mProject = Project
    Set mPlan = New ManifestPlan
    mPlan.Take Project
    IsQuiet.Value = Abs(mPlan.IsYes(Project.Setting("Unattended")))
    ThreadWay(IIf(mPlan.IsYes(Project.Setting("ThreadPerObject")), 0, 1)).Value = True
    ThreadText.Text = Project.Setting("MaxNumberOfThreads", "1")
    IsLicensed.Value = Abs(mPlan.IsYes(Project.Setting("RequireLicenseKey")))
    ShowForType
    For k = 0 To 5
        InfoList.AddItem Choose(k + 1, "Comments", "Company Name", "File Description", "Legal Copyright", "Legal Trademarks", "Product Name")
        mInfo(k) = Project.Setting(InfoKey(k))
    Next
    InfoList.ListIndex = 0
    Show vbModal, MainWindow
    If Not mTaken Then Exit Function
    Ask = True
    If TypeList.ListIndex >= 0 Then If LCase$(kinds(TypeList.ListIndex)) <> LCase$(Project.Setting("Type")) Then Project.PutSetting "Type", kinds(TypeList.ListIndex), False
    Project.PutSetting "Startup", StartList.Text, True
    Project.PutSetting "IconForm", IconList.Text, True
    If Trim$(NameText.Text) <> Project.Name Then Project.PutSetting "Name", Trim$(NameText.Text), True
    Project.PutSetting "ExeName32", Trim$(FileText.Text), True
    Project.PutSetting "Description", AboutText.Text, True
    Project.PutSetting "Title", TitleText.Text, True
    Project.PutSetting "Command32", LineText.Text, True
    Project.PutSetting "CondComp", CondText.Text, True
    If MajorText.Text <> Project.Setting("MajorVer", "1") Then Project.PutSetting "MajorVer", CStr(Val(MajorText.Text)), False
    If MinorText.Text <> Project.Setting("MinorVer", "0") Then Project.PutSetting "MinorVer", CStr(Val(MinorText.Text)), False
    If RevText.Text <> Project.Setting("RevisionVer", "0") Then Project.PutSetting "RevisionVer", CStr(Val(RevText.Text)), False
    was = Val(Project.Setting("AutoIncrementVer")) <> 0
    If was <> (UpEach.Value = vbChecked) Then Project.PutSetting "AutoIncrementVer", IIf(was, "0", "1"), False
    was = LCase$(Project.Setting("Console")) = "yes"
    If was <> (IsConsole.Value = vbChecked) Then Project.PutSetting "Console", IIf(was, "No", "Yes"), False
    mPlan.PutInto Project
    was = mPlan.IsYes(Project.Setting("Unattended"))
    If was <> (IsQuiet.Value = vbChecked) Then Project.PutSetting "Unattended", IIf(was, "0", "-1"), False
    If TypeList.ListIndex = 1 Then
        was = mPlan.IsYes(Project.Setting("ThreadPerObject"))
        If was <> ThreadWay(0).Value Then Project.PutSetting "ThreadPerObject", IIf(was, "0", "-1"), False
        k = 1
        If Val(ThreadText.Text) > 1 Then If Val(ThreadText.Text) < 32767 Then k = Val(ThreadText.Text) Else k = 32767
        If ThreadWay(1).Value And k <> Val(Project.Setting("MaxNumberOfThreads", "1")) Then Project.PutSetting "MaxNumberOfThreads", CStr(k), False
    End If
    If TypeList.ListIndex = 3 Then
        was = mPlan.IsYes(Project.Setting("RequireLicenseKey"))
        If was <> (IsLicensed.Value = vbChecked) Then Project.PutSetting "RequireLicenseKey", IIf(was, "0", "-1"), False
    End If
    Project.PutSetting "HelpFile", Trim$(HelpText.Text), True
    If Trim$(HelpIdText.Text) <> Project.Setting("HelpContextID", "0") Then Project.PutSetting "HelpContextID", CStr(Val(HelpIdText.Text)), True
    PutOrDrop Project, "Library", Trim$(LibraryText.Text)
    For k = 0 To 5
        PutOrDrop Project, InfoKey(k), mInfo(k)
    Next
End Function

Private Sub PickIn(ByVal List As ComboBox, ByVal Text As String)
    Dim k As Long
    For k = 0 To List.ListCount - 1
        If LCase$(List.List(k)) = LCase$(Text) Then List.ListIndex = k: Exit Sub
    Next
    ' (what the file has stays to be chosen)
    List.AddItem Text
    List.ListIndex = List.NewIndex
End Sub

' (written with the rest, when this dialog is confirmed)
Private Sub LookButton_Click()
    Dim p As ManifestPlan
    On Error GoTo Fault
    Set p = mPlan.Copy()
    p.InProcess = (TypeList.ListIndex = 2 Or TypeList.ListIndex = 3)
    If ManifestBox.Ask(p, mProject.Name) Then Set mPlan = p
    Unload ManifestBox
    Exit Sub
Fault:
    Oops "LookButton_Click"
End Sub

Private Sub TakeIt_Click()
    On Error GoTo Fault
    If Not MainWindow.IsGoodName(Trim$(NameText.Text)) Then MsgBox "'" & NameText.Text & "' cannot be the name of a project.", vbExclamation, IDE_NAME: Exit Sub
    mTaken = True
    Hide
    Exit Sub
Fault:
    Oops "TakeIt_Click"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub
