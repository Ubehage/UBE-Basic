VERSION 5.00
Begin VB.Form ProcBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Add Procedure"
   ClientHeight    =   2940
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5100
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2940
   ScaleWidth      =   5100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label Label1
      Caption         =   "&Name:"
      Height          =   240
      Left            =   180
      TabIndex        =   0
      Top             =   225
      Width           =   900
   End
   Begin VB.TextBox NameText
      Height          =   345
      Left            =   1140
      TabIndex        =   1
      Top             =   180
      Width           =   3780
   End
   Begin VB.Frame Frame1
      Caption         =   "Type"
      Height          =   690
      Left            =   180
      TabIndex        =   2
      Top             =   660
      Width           =   4740
      Begin VB.OptionButton KindOf
         Caption         =   "&Sub"
         Height          =   270
         Index           =   0
         Left            =   180
         TabIndex        =   3
         Top             =   270
         Value           =   -1  'True
         Width           =   1350
      End
      Begin VB.OptionButton KindOf
         Caption         =   "&Function"
         Height          =   270
         Index           =   1
         Left            =   1650
         TabIndex        =   4
         Top             =   270
         Width           =   1350
      End
      Begin VB.OptionButton KindOf
         Caption         =   "&Property"
         Height          =   270
         Index           =   2
         Left            =   3120
         TabIndex        =   5
         Top             =   270
         Width           =   1350
      End
   End
   Begin VB.Frame Frame2
      Caption         =   "Scope"
      Height          =   690
      Left            =   180
      TabIndex        =   6
      Top             =   1470
      Width           =   4740
      Begin VB.OptionButton ScopeOf
         Caption         =   "Pu&blic"
         Height          =   270
         Index           =   0
         Left            =   180
         TabIndex        =   7
         Top             =   270
         Value           =   -1  'True
         Width           =   1350
      End
      Begin VB.OptionButton ScopeOf
         Caption         =   "Pri&vate"
         Height          =   270
         Index           =   1
         Left            =   1650
         TabIndex        =   8
         Top             =   270
         Width           =   1350
      End
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Left            =   2040
      TabIndex        =   9
      Top             =   2340
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Left            =   3540
      TabIndex        =   10
      Top             =   2340
      Width           =   1380
   End
End
Attribute VB_Name = "ProcBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTaken As Boolean

' The first line of the procedure and what ends it, with vbLf between them; "": cancelled. Of a property: its Get and its Let.
Public Function Ask() As String
    Dim v As String, n As String
    mTaken = False                            ' (a form keeps its variables when it is unloaded)
    Dress Me
    Show vbModal, MainWindow
    If Not mTaken Then Exit Function
    v = IIf(ScopeOf(0).Value, "Public ", "Private ")
    n = Trim$(NameText.Text)
    If KindOf(0).Value Then
        Ask = v & "Sub " & n & "()" & vbLf & "End Sub"
    ElseIf KindOf(1).Value Then
        Ask = v & "Function " & n & "() As Variant" & vbLf & "End Function"
    Else
        Ask = v & "Property Get " & n & "() As Variant" & vbCrLf & vbCrLf & "End Property" & vbCrLf & vbCrLf & v & "Property Let " & n & "(ByVal NewValue As Variant)" & vbLf & "End Property"
    End If
End Function

Private Sub Form_Activate()
    On Error GoTo Fault
    NameText.SetFocus
    Exit Sub
Fault:
    Oops "Form_Activate"
End Sub

Private Sub TakeIt_Click()
    On Error GoTo Fault
    If Not MainWindow.IsGoodName(Trim$(NameText.Text)) Then MsgBox "'" & NameText.Text & "' cannot be the name of a procedure.", vbExclamation, IDE_NAME: Exit Sub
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
