VERSION 5.00
Begin VB.Form WatchBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Watch"
   ClientHeight    =   3750
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6450
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3750
   ScaleWidth      =   6450
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label1
      Caption         =   "&Expression:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   180
      Width           =   6000
   End
   Begin VB.TextBox Expression
      Height          =   345
      Left            =   180
      TabIndex        =   1
      Top             =   450
      Width           =   6090
   End
   Begin VB.Frame Frame1
      Caption         =   "Context"
      Height          =   930
      Left            =   180
      TabIndex        =   2
      Top             =   930
      Width           =   6090
      Begin VB.CheckBox EveryWhere
         Caption         =   "&All procedures of all modules"
         Height          =   270
         Left            =   180
         TabIndex        =   3
         Top             =   270
         Width           =   5700
      End
      Begin VB.Label Context
         Caption         =   ""
         Height          =   240
         Left            =   180
         TabIndex        =   4
         Top             =   600
         UseMnemonic     =   0   'False
         Width           =   5700
      End
   End
   Begin VB.Frame Frame2
      Caption         =   "Watch Type"
      Height          =   1110
      Left            =   180
      TabIndex        =   5
      Top             =   1980
      Width           =   6090
      Begin VB.OptionButton KindOf
         Caption         =   "&Watch Expression"
         Height          =   270
         Index           =   0
         Left            =   180
         TabIndex        =   6
         Top             =   240
         Width           =   5700
      End
      Begin VB.OptionButton KindOf
         Caption         =   "Break When Value Is &True"
         Height          =   270
         Index           =   1
         Left            =   180
         TabIndex        =   7
         Top             =   510
         Width           =   5700
      End
      Begin VB.OptionButton KindOf
         Caption         =   "Break When Value &Changes"
         Height          =   270
         Index           =   2
         Left            =   180
         TabIndex        =   8
         Top             =   780
         Width           =   5700
      End
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   3390
      TabIndex        =   9
      Top             =   3210
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   4890
      TabIndex        =   10
      Top             =   3210
      Width           =   1380
   End
End
Attribute VB_Name = "WatchBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTaken As Boolean

' W: expression, kind, module, procedure; as the user leaves them. False: cancelled.
Public Function Ask(ByRef W() As String, ByVal IsEdit As Boolean) As Boolean
    mTaken = False                            ' (a form keeps its variables when it is unloaded)
    If IsEdit Then Caption = "Edit Watch"
    Dress Me
    Expression.Text = W(0)
    KindOf(Val(W(1))).Value = True
    EveryWhere.Value = IIf(W(2) = "*", vbChecked, vbUnchecked)
    If W(2) = "*" Then EveryWhere.Enabled = False
    Context.Caption = "Else only in: " & IIf(W(2) = "*", "-", W(2) & IIf(W(3) = "*", "", "." & W(3)))
    Show vbModal, MainWindow
    If Not mTaken Or Trim$(Expression.Text) = "" Then Exit Function
    W(0) = Trim$(Expression.Text)
    W(1) = IIf(KindOf(1).Value, "1", IIf(KindOf(2).Value, "2", "0"))
    If EveryWhere.Value = vbChecked Then W(2) = "*": W(3) = "*"
    Ask = True
End Function

Private Sub Form_Activate()
    On Error GoTo Fault
    Expression.SetFocus
    Expression.SelStart = 0
    Expression.SelLength = Len(Expression.Text)
    Exit Sub
Fault:
    Oops "Form_Activate"
End Sub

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
