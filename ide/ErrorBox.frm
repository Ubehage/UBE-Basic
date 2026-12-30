VERSION 5.00
Begin VB.Form ErrorBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "UBE"
   ClientHeight    =   2850
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6600
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2850
   ScaleWidth      =   6600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Label TextShown
      Caption         =   ""
      Height          =   1650
      Left            =   240
      TabIndex        =   0
      Top             =   240
      UseMnemonic     =   0   'False
      Width           =   6120
   End
   Begin VB.CommandButton DebugIt
      Caption         =   "&Debug"
      Default         =   -1  'True
      Height          =   420
      Left            =   4860
      TabIndex        =   1
      Top             =   2220
      Width           =   1500
   End
   Begin VB.CommandButton EndIt
      Caption         =   "&End"
      Height          =   420
      Left            =   3270
      TabIndex        =   2
      Top             =   2220
      Width           =   1500
   End
End
Attribute VB_Name = "ErrorBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' A run-time error that nothing in the program handles (as VB6's box): End or Debug.
Option Explicit

Private mAnswer As Long

Public Function Ask(ByVal Number As Long, ByVal Text As String) As Long
    Dress Me, True
    TextShown.Caption = "Run-time error '" & Number & "':" & vbCrLf & vbCrLf & Text
    mAnswer = 2
    Show vbModal, MainWindow
    Ask = mAnswer
End Function

Private Sub EndIt_Click()
    On Error GoTo Fault
    mAnswer = 1
    Hide
    Exit Sub
Fault:
    Oops "EndIt_Click"
End Sub

Private Sub DebugIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "DebugIt_Click"
End Sub
