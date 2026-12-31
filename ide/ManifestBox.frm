VERSION 5.00
Begin VB.Form ManifestBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Look and Manifest"
   ClientHeight    =   6360
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7500
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6360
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
      Height          =   4440
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   480
      Width           =   7500
      Begin VB.Label Label1
         Caption         =   "&Look of the controls:"
         Height          =   240
         Left            =   180
         TabIndex        =   1
         Top             =   90
         Width           =   7140
      End
      Begin VB.ComboBox LookList
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   360
         Width           =   7140
      End
      Begin VB.Label Note
         Height          =   480
         Index           =   0
         Left            =   180
         TabIndex        =   3
         Top             =   780
         UseMnemonic     =   0   'False
         Width           =   7140
      End
      Begin VB.Label Label2
         Caption         =   "&Rights of the program:"
         Height          =   240
         Left            =   180
         TabIndex        =   4
         Top             =   1530
         Width           =   7140
      End
      Begin VB.ComboBox LevelList
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1800
         Width           =   7140
      End
      Begin VB.Label Note
         Height          =   480
         Index           =   1
         Left            =   180
         TabIndex        =   6
         Top             =   2220
         UseMnemonic     =   0   'False
         Width           =   7140
      End
      Begin VB.Label Label3
         Caption         =   "&Screens with larger text or a high resolution:"
         Height          =   240
         Left            =   180
         TabIndex        =   7
         Top             =   2970
         Width           =   7140
      End
      Begin VB.ComboBox DpiList
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   3240
         Width           =   7140
      End
      Begin VB.Label Note
         Height          =   480
         Index           =   2
         Left            =   180
         TabIndex        =   9
         Top             =   3660
         UseMnemonic     =   0   'False
         Width           =   7140
      End
   End
   Begin VB.Frame Page
      BorderStyle     =   0  'None
      Height          =   4440
      Index           =   1
      Left            =   0
      TabIndex        =   10
      Top             =   480
      Width           =   7500
      Begin VB.CheckBox Extra
         Caption         =   "A new kind of &heap, which often needs less memory (HeapType)"
         Height          =   270
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   90
         Width           =   7140
      End
      Begin VB.CheckBox Extra
         Caption         =   "Paths &longer than 260 characters (LongPathAware)"
         Height          =   270
         Index           =   1
         Left            =   180
         TabIndex        =   12
         Top             =   420
         Width           =   7140
      End
      Begin VB.CheckBox Extra
         Caption         =   "S&harp text in windows that Windows enlarges (GdiScaling)"
         Height          =   270
         Index           =   2
         Left            =   180
         TabIndex        =   13
         Top             =   750
         Width           =   7140
      End
      Begin VB.CheckBox Extra
         Caption         =   "&Fine steps of the mouse wheel and the touchpad (HighResolutionScrolling)"
         Height          =   270
         Index           =   3
         Left            =   180
         TabIndex        =   14
         Top             =   1080
         Width           =   7140
      End
      Begin VB.CheckBox Extra
         Caption         =   "&Printer drivers run in a process of their own (PrinterDriverIsolation)"
         Height          =   270
         Index           =   4
         Left            =   180
         TabIndex        =   15
         Top             =   1410
         Width           =   7140
      End
      Begin VB.CheckBox Extra
         Caption         =   "EnumWindows finds &modern apps too (DisableWindowFiltering)"
         Height          =   270
         Index           =   5
         Left            =   180
         TabIndex        =   16
         Top             =   1740
         Width           =   7140
      End
      Begin VB.CheckBox Extra
         Caption         =   "&Controls the windows of administrators' programs (UIAccess)"
         Height          =   270
         Index           =   6
         Left            =   180
         TabIndex        =   17
         Top             =   2070
         Width           =   7140
      End
      Begin VB.Label Label4
         Caption         =   "That works only in a program that is signed and installed in a protected folder."
         Height          =   240
         Left            =   465
         TabIndex        =   18
         Top             =   2370
         Width           =   6855
      End
      Begin VB.Label Label5
         Caption         =   "Code page for ANSI &texts (ActiveCodePage):"
         Height          =   240
         Left            =   180
         TabIndex        =   19
         Top             =   2805
         Width           =   4400
      End
      Begin VB.ComboBox CodeList
         Left            =   4680
         TabIndex        =   20
         Top             =   2760
         Width           =   2640
      End
      Begin VB.Label Label6
         Caption         =   "Ma&nifest:"
         Height          =   240
         Left            =   180
         TabIndex        =   21
         Top             =   3300
         Width           =   3000
      End
      Begin VB.ComboBox SourceList
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   3570
         Width           =   2700
      End
      Begin VB.TextBox FileText
         Height          =   345
         Left            =   2970
         TabIndex        =   23
         Top             =   3570
         Width           =   3870
      End
      Begin VB.CommandButton FindIt
         Caption         =   "..."
         Height          =   345
         Left            =   6930
         TabIndex        =   24
         Top             =   3570
         Width           =   390
      End
   End
   Begin VB.Label Notice
      Height          =   480
      Left            =   180
      TabIndex        =   25
      Top             =   5100
      UseMnemonic     =   0   'False
      Width           =   7140
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   4470
      TabIndex        =   26
      Top             =   5790
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   5940
      TabIndex        =   27
      Top             =   5790
      Width           =   1380
   End
End
Attribute VB_Name = "ManifestBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' How Windows runs the program: the usual choices on the first page, the rare ones on the second. ManifestPlan has them; ProjectBox writes them.
Option Explicit

Private Const PLAIN_PAGE As String = "The user's language"

Private mPlan As ManifestPlan
Private mTaken As Boolean
Private mFilling As Boolean

Private Function ExtraKey(ByVal Index As Long) As String
    ExtraKey = Split("HeapType|LongPathAware|GdiScaling|HighResolutionScrolling|PrinterDriverIsolation|DisableWindowFiltering|UIAccess", "|")(Index)
End Function

' Lets the user change Plan. False: it is to be thrown away.
Public Function Ask(ByVal Plan As ManifestPlan, ByVal ProjectName As String) As Boolean
    Dim k As Long
    mTaken = False                            ' (a form keeps its variables when it is unloaded)
    Set mPlan = Plan
    Dress Me
    Caption = ProjectName & " - " & Caption
    Pages.CanClose = False: Pages.Count = 2: Pages.SetTab 0, "General", False: Pages.SetTab 1, "Advanced", False: Pages.Active = True
    mFilling = True
    Fill LookList, "VisualStyles"
    Fill LevelList, "ExecutionLevel"
    Fill DpiList, "DpiAwareness"
    Fill SourceList, "Manifest"
    If SourceList.ListIndex = 2 Then FileText.Text = Plan.Value("Manifest")
    For k = 0 To 6
        Extra(k).Value = Plan.Choice(ExtraKey(k))
    Next
    CodeList.AddItem PLAIN_PAGE: CodeList.AddItem "UTF-8": CodeList.AddItem "Legacy"
    CodeList.Text = IIf(Plan.Value("ActiveCodePage") = "", PLAIN_PAGE, Plan.Value("ActiveCodePage"))
    mFilling = False
    ShowPage 0
    Tell
    Show vbModal, ProjectBox
    Set mPlan = Nothing
    Ask = mTaken
End Function

Private Sub Fill(ByVal List As ComboBox, ByVal Key As String)
    Dim c() As String, k As Long
    c = mPlan.Choices(Key)
    For k = 0 To UBound(c)
        List.AddItem Mid$(c(k), InStr(c(k), "=") + 1)
    Next
    List.ListIndex = mPlan.Choice(Key)
End Sub

' What goes with the choices: explanations, and what has no effect is gray.
Private Sub Tell()
    Dim k As Long, off As Boolean
    off = mPlan.OnlyLook
    LookList.Enabled = Not mPlan.LookIsGiven
    LevelList.Enabled = Not off: DpiList.Enabled = Not off: CodeList.Enabled = Not off
    For k = 0 To 6
        Extra(k).Enabled = Not off
    Next
    FileText.Enabled = (SourceList.ListIndex = 2): FindIt.Enabled = FileText.Enabled
    Note(0).Caption = IIf(LookList.ListIndex = LookList.ListCount - 1, "Flat gray controls with raised edges, on Windows and Linux.", "Buttons, lists and the other controls look like those of the system. On Linux too.")
    Select Case LevelList.ListIndex
    Case 0: Note(1).Caption = "Right for most programs: it starts without a question."
    Case 1: Note(1).Caption = "An administrator is asked by Windows at each start; for other users it starts without a question."
    Case 2: Note(1).Caption = "Windows asks at each start; users who are not administrators need the password of one. Only for programs that change Windows itself."
    Case Else: Note(1).Caption = "UBE-Basic does not know this value."
    End Select
    Select Case DpiList.ListIndex
    Case 0: Note(2).Caption = "Forms get their size when the program starts. On a screen with another scale Windows enlarges them."
    Case 1: Note(2).Caption = "Every form has the right size, with texts that are a little blurred."
    Case 2, 3: Note(2).Caption = "Windows enlarges nothing. UBE-Basic's forms do not change their size yet when they are moved to a screen with another scale."
    Case Else: Note(2).Caption = "UBE-Basic does not know this value."
    End Select
    Notice.Caption = mPlan.Notice()
End Sub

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

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Fault
    If KeyCode = vbKeyTab And (Shift And vbCtrlMask) <> 0 Then
        KeyCode = 0
        ShowPage 1 - Pages.Chosen
        If Pages.Chosen = 1 Then
            If Extra(0).Enabled Then Extra(0).SetFocus Else SourceList.SetFocus
        ElseIf LookList.Enabled Then
            LookList.SetFocus
        End If
    End If
    Exit Sub
Fault:
    Oops "Form_KeyDown"
End Sub

Private Sub Pick(ByVal List As ComboBox, ByVal Key As String)
    If mFilling Then Exit Sub
    mPlan.Choice(Key) = List.ListIndex
    Tell
End Sub

Private Sub LookList_Click()
    On Error GoTo Fault
    Pick LookList, "VisualStyles"
    Exit Sub
Fault:
    Oops "LookList_Click"
End Sub

Private Sub LevelList_Click()
    On Error GoTo Fault
    Pick LevelList, "ExecutionLevel"
    Exit Sub
Fault:
    Oops "LevelList_Click"
End Sub

Private Sub DpiList_Click()
    On Error GoTo Fault
    Pick DpiList, "DpiAwareness"
    Exit Sub
Fault:
    Oops "DpiList_Click"
End Sub

Private Sub SourceList_Click()
    On Error GoTo Fault
    If mFilling Then Exit Sub
    mPlan.Choice("Manifest") = SourceList.ListIndex
    If SourceList.ListIndex = 2 And Trim$(FileText.Text) <> "" Then mPlan.Value("Manifest") = Trim$(FileText.Text)
    Tell
    Exit Sub
Fault:
    Oops "SourceList_Click"
End Sub

Private Sub FileText_Change()
    On Error GoTo Fault
    If mFilling Or SourceList.ListIndex <> 2 Then Exit Sub
    mPlan.Value("Manifest") = Trim$(FileText.Text)
    Tell
    Exit Sub
Fault:
    Oops "FileText_Change"
End Sub

Private Sub FindIt_Click()
    Dim s As String
    On Error GoTo Fault
    s = AskFile("Manifest", False, "Manifests|*.manifest;*.xml|All Files|*.*", mPlan.Folder, "")
    If s <> "" Then FileText.Text = WrittenPath(mPlan.Folder, s)
    Exit Sub
Fault:
    Oops "FindIt_Click"
End Sub

Private Sub Extra_Click(Index As Integer)
    On Error GoTo Fault
    If Not mFilling Then mPlan.Choice(ExtraKey(Index)) = Extra(Index).Value
    Exit Sub
Fault:
    Oops "Extra_Click"
End Sub

Private Sub TakeIt_Click()
    Dim s As String
    On Error GoTo Fault
    If SourceList.ListIndex = 2 And Trim$(FileText.Text) = "" Then
        ShowPage 1
        MsgBox "Name the file of the manifest.", vbExclamation, IDE_NAME
        FileText.SetFocus
        Exit Sub
    End If
    s = Trim$(CodeList.Text)
    If s = PLAIN_PAGE Then s = ""
    If s <> mPlan.Value("ActiveCodePage") And Not mPlan.IsCodePage(s) Then
        ShowPage 1
        MsgBox "The code page is UTF-8, Legacy or the name of a language, for example da-DK.", vbExclamation, IDE_NAME
        If CodeList.Enabled Then CodeList.SetFocus
        Exit Sub
    End If
    mPlan.Value("ActiveCodePage") = s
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
