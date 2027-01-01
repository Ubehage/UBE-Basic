VERSION 5.00
Begin VB.Form NewBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "New Project"
   ClientHeight    =   3600
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5100
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3600
   ScaleWidth      =   5100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox Kinds
      Height          =   2250
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   4740
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   2040
      TabIndex        =   1
      Top             =   2580
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   3540
      TabIndex        =   2
      Top             =   2580
      Width           =   1380
   End
   Begin VB.CheckBox NotAgain
      Caption         =   "&Don't show this dialog in the future"
      Height          =   270
      Left            =   180
      TabIndex        =   3
      Top             =   3150
      Width           =   4740
   End
End
Attribute VB_Name = "NewBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mAnswer As Long

' 1 a program with windows, 2 a console program, 3 ActiveX DLL, 4 ActiveX EXE, 5 ActiveX control; 0: cancelled.
' AtStart: with VB6's check box for the next starts (OptPrompt).
Public Function Ask(ByVal AtStart As Boolean) As Long
    mAnswer = 0                               ' (a form keeps its variables when it is unloaded)
    NotAgain.Visible = AtStart
    If Not AtStart Then Height = Height - 450
    Dress Me
    Kinds.AddItem "Standard EXE"
    Kinds.AddItem "Console Program"
    Kinds.AddItem "ActiveX DLL"
    Kinds.AddItem "ActiveX EXE"
    Kinds.AddItem "ActiveX Control"
    Kinds.ListIndex = 0
    Show vbModal, MainWindow
    Ask = mAnswer
    If AtStart And NotAgain.Value = vbChecked Then OptPrompt = False: SaveOptions
End Function

Private Sub TakeIt_Click()
    On Error GoTo Fault
    mAnswer = Kinds.ListIndex + 1
    Hide
    Exit Sub
Fault:
    Oops "TakeIt_Click"
End Sub

Private Sub Kinds_DblClick()
    On Error GoTo Fault
    TakeIt_Click
    Exit Sub
Fault:
    Oops "Kinds_DblClick"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub
