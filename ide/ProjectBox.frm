VERSION 5.00
Begin VB.Form ProjectBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Project Properties"
   ClientHeight    =   6240
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7500
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   7500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label1
      Caption         =   "Project &Type:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   2250
   End
   Begin VB.ComboBox TypeList
      Left            =   180
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   450
      Width           =   3450
   End
   Begin VB.Label Label2
      Caption         =   "&Startup Object:"
      Height          =   240
      Left            =   3870
      TabIndex        =   2
      Top             =   180
      Width           =   2250
   End
   Begin VB.ComboBox StartList
      Left            =   3870
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   450
      Width           =   3450
   End
   Begin VB.Label Label3
      Caption         =   "Project &Name:"
      Height          =   240
      Left            =   180
      TabIndex        =   4
      Top             =   930
      Width           =   2250
   End
   Begin VB.TextBox NameText
      Height          =   345
      Left            =   180
      TabIndex        =   5
      Top             =   1200
      Width           =   3450
   End
   Begin VB.Label Label4
      Caption         =   "Program File Nam&e:"
      Height          =   240
      Left            =   3870
      TabIndex        =   6
      Top             =   930
      Width           =   2250
   End
   Begin VB.TextBox FileText
      Height          =   345
      Left            =   3870
      TabIndex        =   7
      Top             =   1200
      Width           =   3450
   End
   Begin VB.Label Label5
      Caption         =   "Project &Description:"
      Height          =   240
      Left            =   180
      TabIndex        =   8
      Top             =   1680
      Width           =   3000
   End
   Begin VB.TextBox AboutText
      Height          =   345
      Left            =   180
      TabIndex        =   9
      Top             =   1950
      Width           =   7140
   End
   Begin VB.Label Label6
      Caption         =   "Ti&tle:"
      Height          =   240
      Left            =   180
      TabIndex        =   10
      Top             =   2430
      Width           =   2250
   End
   Begin VB.TextBox TitleText
      Height          =   345
      Left            =   180
      TabIndex        =   11
      Top             =   2700
      Width           =   3450
   End
   Begin VB.Label Label7
      Caption         =   "&Icon (a form):"
      Height          =   240
      Left            =   3870
      TabIndex        =   12
      Top             =   2430
      Width           =   2250
   End
   Begin VB.ComboBox IconList
      Left            =   3870
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   2700
      Width           =   3450
   End
   Begin VB.Label Label8
      Caption         =   "&Command Line Arguments (while debugging):"
      Height          =   240
      Left            =   180
      TabIndex        =   14
      Top             =   3180
      Width           =   6000
   End
   Begin VB.TextBox LineText
      Height          =   345
      Left            =   180
      TabIndex        =   15
      Top             =   3450
      Width           =   7140
   End
   Begin VB.Label Label9
      Caption         =   "Conditional Compilation Ar&guments (A = 1 : B = 2):"
      Height          =   240
      Left            =   180
      TabIndex        =   16
      Top             =   3930
      Width           =   6000
   End
   Begin VB.TextBox CondText
      Height          =   345
      Left            =   180
      TabIndex        =   17
      Top             =   4200
      Width           =   7140
   End
   Begin VB.Frame Frame1
      Caption         =   "Version Number"
      Height          =   900
      Left            =   180
      TabIndex        =   18
      Top             =   4710
      Width           =   4590
      Begin VB.Label Label10
         Caption         =   "&Major:"
         Height          =   240
         Left            =   150
         TabIndex        =   19
         Top             =   360
         Width           =   630
      End
      Begin VB.TextBox MajorText
         Height          =   345
         Left            =   780
         TabIndex        =   20
         Top             =   300
         Width           =   660
      End
      Begin VB.Label Label11
         Caption         =   "Mi&nor:"
         Height          =   240
         Left            =   1560
         TabIndex        =   21
         Top             =   360
         Width           =   630
      End
      Begin VB.TextBox MinorText
         Height          =   345
         Left            =   2190
         TabIndex        =   22
         Top             =   300
         Width           =   660
      End
      Begin VB.Label Label12
         Caption         =   "&Rev:"
         Height          =   240
         Left            =   2970
         TabIndex        =   23
         Top             =   360
         Width           =   480
      End
      Begin VB.TextBox RevText
         Height          =   345
         Left            =   3450
         TabIndex        =   24
         Top             =   300
         Width           =   900
      End
   End
   Begin VB.CheckBox UpEach
      Caption         =   "A&uto Increment"
      Height          =   270
      Left            =   4950
      TabIndex        =   25
      Top             =   4890
      Width           =   2400
   End
   Begin VB.CheckBox IsConsole
      Caption         =   "Console &Program (UBE)"
      Height          =   270
      Left            =   4950
      TabIndex        =   26
      Top             =   5250
      Width           =   2400
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   4440
      TabIndex        =   27
      Top             =   5730
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   5940
      TabIndex        =   28
      Top             =   5730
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

' Shows the settings and changes those that the user changes. False: nothing was changed.
Public Function Ask(ByVal Project As ProjectDoc) As Boolean
    Dim d As ModuleDoc, k As Long, s As String, kinds() As String, was As Boolean
    mTaken = False                            ' (a form keeps its variables when it is unloaded)
    If Project Is Nothing Then Exit Function
    Caption = Project.Name & " - " & Caption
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
