VERSION 5.00
Begin VB.Form ChangeBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "UBE"
   ClientHeight    =   2550
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7200
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2550
   ScaleWidth      =   7200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label TextShown
      Caption         =   ""
      Height          =   1500
      Left            =   240
      TabIndex        =   0
      Top             =   240
      UseMnemonic     =   0   'False
      Width           =   6720
   End
   Begin VB.CommandButton RestartIt
      Caption         =   "&Restart"
      Default         =   -1  'True
      Height          =   420
      Left            =   1080
      TabIndex        =   1
      Top             =   1920
      Width           =   1500
   End
   Begin VB.CommandButton WithoutIt
      Caption         =   "&Go On without the Changes"
      Height          =   420
      Left            =   2670
      TabIndex        =   2
      Top             =   1920
      Width           =   2700
   End
   Begin VB.CommandButton StayIt
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   420
      Left            =   5460
      TabIndex        =   3
      Top             =   1920
      Width           =   1500
   End
End
Attribute VB_Name = "ChangeBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' The stopped program cannot take the changed code: restart (1), go on with the code as it was (2), or stay in break mode (3).
Option Explicit

Private mAnswer As Long

Public Function Ask(ByVal Reason As String) As Long
    Dress Me, True
    TextShown.Caption = "The program cannot go on with the changed code: " & Reason & "." & vbCrLf & vbCrLf & _
        "Restart begins it again with the changes. Go On without the Changes puts the code back as the program has it; one Undo in each module brings the changes back."
    mAnswer = 3
    Show vbModal, MainWindow
    Ask = mAnswer
End Function

Private Sub RestartIt_Click()
    On Error GoTo Fault
    mAnswer = 1
    Hide
    Exit Sub
Fault:
    Oops "RestartIt_Click"
End Sub

Private Sub WithoutIt_Click()
    On Error GoTo Fault
    mAnswer = 2
    Hide
    Exit Sub
Fault:
    Oops "WithoutIt_Click"
End Sub

Private Sub StayIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "StayIt_Click"
End Sub
