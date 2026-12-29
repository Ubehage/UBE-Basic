VERSION 5.00
Begin VB.Form OptionsBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Options"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6450
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   6450
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1
      Caption         =   "Code"
      Height          =   2580
      Left            =   180
      TabIndex        =   0
      Top             =   120
      Width           =   6090
   End
   Begin VB.CheckBox SyntaxBox
      Caption         =   "Auto Synta&x Check (a message box when a line is wrong)"
      Height          =   270
      Left            =   360
      TabIndex        =   1
      Top             =   390
      Width           =   5760
   End
   Begin VB.CheckBox NeedDeclare
      Caption         =   "&Require Variable Declaration (in new modules)"
      Height          =   270
      Left            =   360
      TabIndex        =   2
      Top             =   720
      Width           =   5760
   End
   Begin VB.CheckBox Members
      Caption         =   "Auto &List Members"
      Height          =   270
      Left            =   360
      TabIndex        =   3
      Top             =   1050
      Width           =   5760
   End
   Begin VB.CheckBox Params
      Caption         =   "Auto &Quick Info"
      Height          =   270
      Left            =   360
      TabIndex        =   4
      Top             =   1380
      Width           =   5760
   End
   Begin VB.CheckBox Tips
      Caption         =   "Auto Data &Tips"
      Height          =   270
      Left            =   360
      TabIndex        =   5
      Top             =   1710
      Width           =   5760
   End
   Begin VB.CheckBox Numbers
      Caption         =   "Line &Numbers"
      Height          =   270
      Left            =   360
      TabIndex        =   6
      Top             =   2040
      Width           =   3000
   End
   Begin VB.Label Label1
      Caption         =   "Tab &Width:"
      Height          =   240
      Left            =   3750
      TabIndex        =   7
      Top             =   2070
      Width           =   1140
   End
   Begin VB.TextBox TabText
      Height          =   345
      Left            =   4950
      TabIndex        =   8
      Top             =   2010
      Width           =   750
   End
   Begin VB.Frame Frame2
      Caption         =   "Looks"
      Height          =   840
      Left            =   180
      TabIndex        =   9
      Top             =   2820
      Width           =   6090
   End
   Begin VB.CheckBox DarkLooks
      Caption         =   "&Dark Colours"
      Height          =   270
      Left            =   360
      TabIndex        =   10
      Top             =   3180
      Width           =   1800
   End
   Begin VB.Label Label2
      Caption         =   "&Font:"
      Height          =   240
      Left            =   2250
      TabIndex        =   11
      Top             =   3195
      Width           =   600
   End
   Begin VB.ComboBox FaceList
      Left            =   2880
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   3135
      Width           =   2250
   End
   Begin VB.TextBox PointText
      Height          =   345
      Left            =   5250
      TabIndex        =   13
      Top             =   3135
      Width           =   750
   End
   Begin VB.Frame Frame3
      Caption         =   "Error Trapping"
      Height          =   1380
      Left            =   180
      TabIndex        =   14
      Top             =   3750
      Width           =   2940
   End
   Begin VB.OptionButton TrapOf
      Caption         =   "Break on All &Errors"
      Height          =   270
      Index           =   1
      Left            =   360
      TabIndex        =   15
      Top             =   4020
      Width           =   2550
   End
   Begin VB.OptionButton TrapOf
      Caption         =   "Break in &Class Module"
      Height          =   270
      Index           =   2
      Left            =   360
      TabIndex        =   16
      Top             =   4350
      Width           =   2550
   End
   Begin VB.OptionButton TrapOf
      Caption         =   "Break on &Unhandled Errors"
      Height          =   270
      Index           =   0
      Left            =   360
      TabIndex        =   17
      Top             =   4680
      Width           =   2670
   End
   Begin VB.Frame Frame4
      Caption         =   "When a Program Starts"
      Height          =   1380
      Left            =   3330
      TabIndex        =   18
      Top             =   3750
      Width           =   2940
   End
   Begin VB.OptionButton SaveOf
      Caption         =   "D&on't Save Changes"
      Height          =   270
      Index           =   0
      Left            =   3510
      TabIndex        =   19
      Top             =   4020
      Width           =   2550
   End
   Begin VB.OptionButton SaveOf
      Caption         =   "&Prompt To Save Changes"
      Height          =   270
      Index           =   1
      Left            =   3510
      TabIndex        =   20
      Top             =   4350
      Width           =   2550
   End
   Begin VB.OptionButton SaveOf
      Caption         =   "&Save Changes"
      Height          =   270
      Index           =   2
      Left            =   3510
      TabIndex        =   21
      Top             =   4680
      Width           =   2550
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   3390
      TabIndex        =   22
      Top             =   5400
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   4890
      TabIndex        =   23
      Top             =   5400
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
    SyntaxBox.Value = Abs(OptSyntaxBox): NeedDeclare.Value = Abs(OptDeclare): Members.Value = Abs(OptMembers): Params.Value = Abs(OptParams)
    Tips.Value = Abs(OptTips): Numbers.Value = Abs(OptNumbers): DarkLooks.Value = Abs(OptDark)
    TabText.Text = CStr(OptTab): PointText.Text = CStr(OptPoints)
    For k = 0 To Screen.FontCount - 1
        If IsFixed(Screen.Fonts(k)) Then FaceList.AddItem Screen.Fonts(k): If Screen.Fonts(k) = OptFace Then FaceList.ListIndex = FaceList.NewIndex
    Next
    If FaceList.ListIndex < 0 Then FaceList.AddItem OptFace: FaceList.ListIndex = FaceList.NewIndex
    TrapOf(Array(0, 2, 1)(OptTrap)).Value = True
    SaveOf(OptSaveFirst).Value = True
    Show vbModal, MainWindow
    If Not mTaken Then Exit Function
    OptSyntaxBox = SyntaxBox.Value = vbChecked: OptDeclare = NeedDeclare.Value = vbChecked: OptMembers = Members.Value = vbChecked: OptParams = Params.Value = vbChecked
    OptTips = Tips.Value = vbChecked: OptNumbers = Numbers.Value = vbChecked: OptDark = DarkLooks.Value = vbChecked
    If Val(TabText.Text) >= 1 And Val(TabText.Text) <= 32 Then OptTab = Val(TabText.Text)
    If Val(Replace(PointText.Text, ",", ".")) >= 5 And Val(Replace(PointText.Text, ",", ".")) <= 48 Then OptPoints = Val(Replace(PointText.Text, ",", "."))
    OptFace = FaceList.Text
    OptTrap = IIf(TrapOf(1).Value, dbgAllErrors, IIf(TrapOf(2).Value, dbgInClassModule, dbgUnhandledErrors))
    OptSaveFirst = IIf(SaveOf(1).Value, 1, IIf(SaveOf(2).Value, 2, 0))
    Ask = True
End Function

' All letters of the font are as wide.
Private Function IsFixed(ByVal Face As String) As Boolean
    If Left$(Face, 1) = "@" Then Exit Function
    Font.Name = Face
    IsFixed = (TextWidth("iiiiiiii") = TextWidth("MMMMMMMM"))
End Function

Private Sub TakeIt_Click()
    mTaken = True
    Hide
End Sub

Private Sub LeaveIt_Click()
    Hide
End Sub
