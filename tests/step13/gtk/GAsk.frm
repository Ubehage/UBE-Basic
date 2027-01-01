VERSION 5.00
Begin VB.GtkForm GAsk
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Question"
   ClientHeight    =   1500
   ClientWidth     =   3600
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.GtkCommandButton Yes
      Caption         =   "&Yes"
      Default         =   -1  'True
      Height          =   420
      Left            =   1200
      TabIndex        =   0
      Top             =   840
      Width           =   1215
   End
   Begin VB.GtkLabel Label1
      Alignment       =   2  'Center
      Caption         =   "Go on?"
      Height          =   315
      Left            =   240
      TabIndex        =   1
      Top             =   300
      Width           =   3135
   End
End
Attribute VB_Name = "GAsk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Yes_Click()
    Tell "Yes"
    Unload Me
End Sub
