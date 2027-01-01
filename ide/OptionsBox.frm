VERSION 5.00
Begin VB.Form OptionsBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Options"
   ClientHeight    =   7290
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6450
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7290
   ScaleWidth      =   6450
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1
      Caption         =   "Code"
      Height          =   1950
      Left            =   180
      TabIndex        =   0
      Top             =   120
      Width           =   6090
      Begin VB.CheckBox SyntaxBox
         Caption         =   "Auto Synta&x Check (a message box when a line is wrong)"
         Height          =   270
         Left            =   180
         TabIndex        =   1
         Top             =   270
         Width           =   5760
      End
      Begin VB.CheckBox NeedDeclare
         Caption         =   "&Require Variable Declaration (in new modules)"
         Height          =   270
         Left            =   180
         TabIndex        =   2
         Top             =   600
         Width           =   5760
      End
      Begin VB.CheckBox Members
         Caption         =   "Auto &List Members"
         Height          =   270
         Left            =   180
         TabIndex        =   3
         Top             =   930
         Width           =   3000
      End
      Begin VB.CheckBox Params
         Caption         =   "Auto &Quick Info"
         Height          =   270
         Left            =   3570
         TabIndex        =   4
         Top             =   930
         Width           =   2400
      End
      Begin VB.CheckBox Tips
         Caption         =   "Auto Data &Tips"
         Height          =   270
         Left            =   180
         TabIndex        =   5
         Top             =   1260
         Width           =   3000
      End
      Begin VB.CheckBox Overviews
         Caption         =   "Code O&verview"
         Height          =   270
         Left            =   3570
         TabIndex        =   6
         Top             =   1260
         Width           =   2400
      End
      Begin VB.CheckBox Numbers
         Caption         =   "Line &Numbers"
         Height          =   270
         Left            =   180
         TabIndex        =   7
         Top             =   1590
         Width           =   3000
      End
      Begin VB.Label Label1
         Caption         =   "Tab &Width:"
         Height          =   240
         Left            =   3570
         TabIndex        =   8
         Top             =   1620
         Width           =   1140
      End
      Begin VB.TextBox TabText
         Height          =   345
         Left            =   4770
         TabIndex        =   9
         Top             =   1560
         Width           =   750
      End
   End
   Begin VB.Frame Frame2
      Caption         =   "Looks"
      Height          =   780
      Left            =   180
      TabIndex        =   10
      Top             =   2190
      Width           =   6090
      Begin VB.CheckBox DarkLooks
         Caption         =   "&Dark Colours"
         Height          =   270
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   1800
      End
      Begin VB.Label Label2
         Caption         =   "&Font:"
         Height          =   240
         Left            =   2070
         TabIndex        =   12
         Top             =   375
         Width           =   600
      End
      Begin VB.ComboBox FaceList
         Left            =   2700
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   315
         Width           =   2250
      End
      Begin VB.TextBox PointText
         Height          =   345
         Left            =   5070
         TabIndex        =   14
         Top             =   315
         Width           =   750
      End
   End
   Begin VB.Frame Frame3
      Caption         =   "Error Trapping"
      Height          =   1380
      Left            =   180
      TabIndex        =   15
      Top             =   3060
      Width           =   2940
      Begin VB.OptionButton TrapOf
         Caption         =   "Break on All &Errors"
         Height          =   270
         Index           =   1
         Left            =   180
         TabIndex        =   16
         Top             =   270
         Width           =   2550
      End
      Begin VB.OptionButton TrapOf
         Caption         =   "Break in &Class Module"
         Height          =   270
         Index           =   2
         Left            =   180
         TabIndex        =   17
         Top             =   600
         Width           =   2550
      End
      Begin VB.OptionButton TrapOf
         Caption         =   "Break on &Unhandled Errors"
         Height          =   270
         Index           =   0
         Left            =   180
         TabIndex        =   18
         Top             =   930
         Width           =   2670
      End
   End
   Begin VB.Frame Frame4
      Caption         =   "When a Program Starts"
      Height          =   1380
      Left            =   3330
      TabIndex        =   19
      Top             =   3060
      Width           =   2940
      Begin VB.OptionButton SaveOf
         Caption         =   "D&on't Save Changes"
         Height          =   270
         Index           =   0
         Left            =   180
         TabIndex        =   20
         Top             =   270
         Width           =   2550
      End
      Begin VB.OptionButton SaveOf
         Caption         =   "&Prompt To Save Changes"
         Height          =   270
         Index           =   1
         Left            =   180
         TabIndex        =   21
         Top             =   600
         Width           =   2550
      End
      Begin VB.OptionButton SaveOf
         Caption         =   "&Save Changes"
         Height          =   270
         Index           =   2
         Left            =   180
         TabIndex        =   22
         Top             =   930
         Width           =   2550
      End
   End
   Begin VB.Frame Frame5
      Caption         =   "Form Grid (twips)"
      Height          =   1230
      Left            =   180
      TabIndex        =   23
      Top             =   4560
      Width           =   6090
      Begin VB.CheckBox GridSeen
         Caption         =   "Sho&w Grid"
         Height          =   270
         Left            =   180
         TabIndex        =   24
         Top             =   360
         Width           =   2400
      End
      Begin VB.CheckBox GridUsed
         Caption         =   "Ali&gn Controls to Grid"
         Height          =   270
         Left            =   3000
         TabIndex        =   25
         Top             =   360
         Width           =   2900
      End
      Begin VB.Label Label3
         Caption         =   "W&idth:"
         Height          =   240
         Left            =   180
         TabIndex        =   26
         Top             =   795
         Width           =   690
      End
      Begin VB.TextBox GridWide
         Height          =   345
         Left            =   900
         TabIndex        =   27
         Top             =   735
         Width           =   720
      End
      Begin VB.Label Label4
         Caption         =   "&Height:"
         Height          =   240
         Left            =   3000
         TabIndex        =   28
         Top             =   795
         Width           =   780
      End
      Begin VB.TextBox GridHigh
         Height          =   345
         Left            =   3840
         TabIndex        =   29
         Top             =   735
         Width           =   720
      End
   End
   Begin VB.Frame Frame6
      Caption         =   "When UBE Starts"
      Height          =   720
      Left            =   180
      TabIndex        =   30
      Top             =   5880
      Width           =   6090
      Begin VB.OptionButton StartOf
         Caption         =   "Pro&mpt for Project"
         Height          =   270
         Index           =   0
         Left            =   180
         TabIndex        =   31
         Top             =   330
         Width           =   2550
      End
      Begin VB.OptionButton StartOf
         Caption         =   "Create Default Pro&ject"
         Height          =   270
         Index           =   1
         Left            =   3000
         TabIndex        =   32
         Top             =   330
         Width           =   2900
      End
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   3390
      TabIndex        =   33
      Top             =   6780
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   4890
      TabIndex        =   34
      Top             =   6780
      Width           =   1380
   End
End
Attribute VB_Name = "OptionsBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTaken As Boolean

' Changes the options (IdeMain). False: cancelled.
Public Function Ask() As Boolean
    Dim k As Long
    mTaken = False                            ' (a form keeps its variables when it is unloaded)
    Dress Me
    SyntaxBox.Value = Abs(OptSyntaxBox): NeedDeclare.Value = Abs(OptDeclare): Members.Value = Abs(OptMembers): Params.Value = Abs(OptParams)
    Tips.Value = Abs(OptTips): Numbers.Value = Abs(OptNumbers): DarkLooks.Value = Abs(OptDark): Overviews.Value = Abs(OptMap)
    GridSeen.Value = Abs(OptGrid): GridUsed.Value = Abs(OptAlign): GridWide.Text = CStr(OptGridX): GridHigh.Text = CStr(OptGridY)
    TabText.Text = CStr(OptTab): PointText.Text = CStr(OptPoints)
    For k = 0 To Screen.FontCount - 1
        If IsFixed(Screen.Fonts(k)) Then FaceList.AddItem Screen.Fonts(k): If Screen.Fonts(k) = OptFace Then FaceList.ListIndex = FaceList.NewIndex
    Next
    If FaceList.ListIndex < 0 Then FaceList.AddItem OptFace: FaceList.ListIndex = FaceList.NewIndex
    TrapOf(Array(0, 2, 1)(OptTrap)).Value = True
    SaveOf(OptSaveFirst).Value = True
    StartOf(IIf(OptPrompt, 0, 1)).Value = True
    Show vbModal, MainWindow
    If Not mTaken Then Exit Function
    OptSyntaxBox = SyntaxBox.Value = vbChecked: OptDeclare = NeedDeclare.Value = vbChecked: OptMembers = Members.Value = vbChecked: OptParams = Params.Value = vbChecked
    OptTips = Tips.Value = vbChecked: OptNumbers = Numbers.Value = vbChecked: OptDark = DarkLooks.Value = vbChecked: OptMap = Overviews.Value = vbChecked
    If Val(TabText.Text) >= 1 And Val(TabText.Text) <= 32 Then OptTab = Val(TabText.Text)
    If Val(Replace(PointText.Text, ",", ".")) >= 5 And Val(Replace(PointText.Text, ",", ".")) <= 48 Then OptPoints = Val(Replace(PointText.Text, ",", "."))
    OptGrid = GridSeen.Value = vbChecked: OptAlign = GridUsed.Value = vbChecked
    If Val(GridWide.Text) >= 30 And Val(GridWide.Text) <= 2880 Then OptGridX = Val(GridWide.Text)
    If Val(GridHigh.Text) >= 30 And Val(GridHigh.Text) <= 2880 Then OptGridY = Val(GridHigh.Text)
    OptFace = FaceList.Text
    OptTrap = IIf(TrapOf(1).Value, dbgAllErrors, IIf(TrapOf(2).Value, dbgInClassModule, dbgUnhandledErrors))
    OptSaveFirst = IIf(SaveOf(1).Value, 1, IIf(SaveOf(2).Value, 2, 0))
    OptPrompt = StartOf(0).Value
    Ask = True
End Function

' All letters of the font are as wide.
Private Function IsFixed(ByVal Face As String) As Boolean
    If Left$(Face, 1) = "@" Then Exit Function
    Font.Name = Face
    IsFixed = (TextWidth("iiiiiiii") = TextWidth("MMMMMMMM"))
End Function

Private Sub TakeIt_Click()
    On Error GoTo Fault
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
