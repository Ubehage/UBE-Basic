VERSION 5.00
Begin VB.Form FShape 
   Caption         =   "Shape"
   ClientHeight    =   1800
   ClientLeft      =   60
   ClientTop       =   600
   ClientWidth     =   3600
   ScaleHeight     =   1800
   ScaleWidth      =   3600
   Begin VB.TextBox Entry 
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   960
      Width           =   1215
   End
   Begin VB.CommandButton Pick 
      Caption         =   "One"
      Height          =   375
      Index           =   1
      Left            =   1680
      TabIndex        =   2
      Top             =   960
      Width           =   855
   End
   Begin VB.CommandButton Pick 
      Caption         =   "None"
      Height          =   375
      Index           =   0
      Left            =   1680
      TabIndex        =   1
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton Press 
      Caption         =   "Press"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "FShape"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mPresses As Long

Public Sub Act(ByVal K As Long)
    Press.Value = True
    Pick(K Mod 2).Value = True
    Entry.Text = "entry " & K
    Width = Width + 150
    Debug.Print K; mPresses
End Sub

Private Sub Press_Click()
    mPresses = mPresses + 1
End Sub
