VERSION 5.00
Begin VB.Form FKid
   Caption         =   "Kid"
   ClientHeight    =   2250
   ClientLeft      =   750
   ClientTop       =   900
   ClientWidth     =   4500
   HelpContextID   =   3
   MDIChild        =   -1  'True
   Begin VB.TextBox Text1
      Height          =   300
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   900
   End
   Begin VB.TextBox Text1
      Height          =   300
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   540
      Width           =   900
   End
   Begin VB.Label Label1
      BackColor       =   &H0080FFFF&
      Caption         =   "Label1"
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   1050
      Width           =   900
   End
   Begin VB.Menu mnuEdit
      Caption         =   "&Edit"
      Begin VB.Menu mnuCopy
         Caption         =   "&Copy"
         Index           =   0
      End
      Begin VB.Menu mnuCopy
         Caption         =   "Copy &all"
         Index           =   1
      End
   End
End
Attribute VB_Name = "FKid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_ContextMenu(X As Single, Y As Single, Cancel As Boolean)
    Ev "Kid.Context " & X & "," & Y
End Sub
Private Sub Text1_ContextMenu(Index As Integer, X As Single, Y As Single, Cancel As Boolean)
    Ev "Text1(" & Index & ").Context " & X & "," & Y
    Cancel = Refuse
End Sub
Private Sub Text1_Help(Index As Integer, Cancel As Boolean)
    Ev "Text1(" & Index & ").Help"
End Sub
Private Sub Label1_Help(Cancel As Boolean)
    Ev "Label1.Help"
    Cancel = True
End Sub
Private Sub Form_Help(Cancel As Boolean)
    Ev "Kid.Help"
End Sub
Private Sub Text1_WindowMessage(Index As Integer, Msg As Long, W As LongPtr, L As LongPtr, Result As LongPtr, Handled As Boolean)
    If Msg = 258 Then Ev "Text1(" & Index & ").Message " & Msg & " " & W
End Sub
Private Sub mnuEdit_Highlight()
    Ev "mnuEdit.Highlight"
End Sub
Private Sub mnuCopy_Highlight(Index As Integer)
    Ev "mnuCopy(" & Index & ").Highlight"
End Sub
Private Sub Form_WindowMessage(Msg As Long, W As LongPtr, L As LongPtr, Result As LongPtr, Handled As Boolean)
    If Msg = 83 Or Msg = 274 Or Msg=513 Then Ev "Kid.Message " & Msg & " " & W
End Sub
Private Sub Form_Move()
    Ev "Kid.Move"
End Sub
Private Sub Form_SizeMoveBegin()
    Ev "Kid.SizeMoveBegin"
End Sub
Private Sub Form_SizeMoveEnd()
    Ev "Kid.SizeMoveEnd"
End Sub
Private Sub Form_Sizing(X As Single, Y As Single, Width As Single, Height As Single)
    If X < 0 Then X = 0
    If Width > 5400 Then Width = 5400
End Sub
