VERSION 5.00
Begin VB.Form FEnd 
   Caption         =   "Menu end"
   ClientHeight    =   3000
   ClientLeft      =   3000
   ClientTop       =   3000
   ClientWidth     =   5400
   LinkTopic       =   "FEnd"
   ScaleHeight     =   3000
   ScaleWidth      =   5400
   Begin VB.Timer Late 
      Enabled         =   0   'False
      Interval        =   2000
      Left            =   600
      Top             =   0
   End
   Begin VB.Timer Early 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuNew 
         Caption         =   "&New"
      End
      Begin VB.Menu mnuMore 
         Caption         =   "&More"
         Begin VB.Menu mnuDeep 
            Caption         =   "&Deep"
         End
      End
   End
End
Attribute VB_Name = "FEnd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' What happens while the menu is open.
Private Sub Early_Timer()
    Early.Enabled = False
    Select Case Mode
    Case "box": Say "  MsgBox": MsgBox "Over the menu", , "Box": Say "  MsgBox is over"
    Case "modal": Say "  its popup menu": PopupMenu mnuFile: Say "  the popup menu is over"
    Case "esc": Say "  Esc": SendKeys "{ESC}"
    Case "away": Say "  another program": Shell App.Path & "/" & App.EXEName & " taker", vbNormalFocus
    End Select
End Sub

Private Sub Late_Timer()
    Late.Enabled = False
    Select Case Mode
    Case "unload", "unloadsub", "unloadpopup": Say "  Unload": Unload Me
    Case "esc": Say "  Esc again": SendKeys "{ESC}"
    End Select
End Sub

Private Sub mnuFile_Click()
    Say "  mnuFile"
End Sub

Private Sub mnuMore_Click()
    Say "  mnuMore"
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Say "  QueryUnload " & UnloadMode
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Say "  Unload event"
End Sub
