VERSION 5.00
Begin VB.Form FHomes 
   Caption         =   "Homes"
   ClientHeight    =   1200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3600
   ScaleHeight     =   1200
   ScaleWidth      =   3600
   Begin VB.TextBox Text1 
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   3300
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   20
      Left            =   120
      Top             =   600
   End
End
Attribute VB_Name = "FHomes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    gLoads = gLoads + 1
    If App.ThreadID <> gThread Then Bad "Load on another thread"
End Sub

Private Sub Text1_Change()
    gChanges = gChanges + 1
    If App.ThreadID <> gThread Then Bad "Change on another thread"
End Sub

Private Sub Timer1_Timer()
    gTicks = gTicks + 1
    If App.ThreadID <> gThread Then Bad "Timer on another thread"
    If gTicks = gUntil Then Unload Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    gLoads = gLoads - 1
End Sub
