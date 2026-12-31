VERSION 5.00
Begin VB.Form FMain 
   Caption         =   "Forms and threads"
   ClientHeight    =   3600
   ClientLeft      =   600
   ClientTop       =   900
   ClientWidth     =   5400
   Begin VB.CommandButton Command1 
      Caption         =   "Zero"
      Height          =   400
      Index           =   0
      Left            =   200
      TabIndex        =   2
      Top             =   1500
      Width           =   1200
   End
   Begin VB.ListBox List1 
      Height          =   1200
      Left            =   3000
      TabIndex        =   1
      Top             =   200
      Width           =   2200
   End
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   200
      TabIndex        =   0
      Text            =   "start"
      Top             =   200
      Width           =   2500
   End
   Begin VB.Label Label1 
      Caption         =   "label"
      Height          =   300
      Left            =   200
      Top             =   800
      Width           =   2500
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuOne 
         Caption         =   "&One"
      End
   End
End
Attribute VB_Name = "FMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Changes As Long
Public Paints As Long

Private Sub Form_Load()
    LoadThread = App.ThreadID
End Sub

Private Sub Form_Paint()
    Paints = Paints + 1
    If Holding Then
        Cls
        Line (0, 0)-(ScaleWidth, ScaleHeight), vbRed
        Line (0, ScaleHeight)-(ScaleWidth, 0), vbBlue
        CurrentX = 2700: CurrentY = 200
        Print "paint"; Paints
    End If
End Sub

Private Sub Text1_Change()
    EventThread = App.ThreadID
    SyncLock Gate
        Changes = Changes + 1
    End SyncLock
End Sub

Private Sub Form_Unload(Cancel As Integer)
    UnloadThread = App.ThreadID
End Sub

' The program's own: runs on the thread that calls it.
Public Function Sum(ByVal A As Long, ByRef B As Long) As Long
    B = B + 1
    Sum = A + B
    OwnThread = App.ThreadID
    Label1.Caption = "sum " & Sum
End Function
