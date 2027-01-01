VERSION 5.00
Begin VB.GtkForm GThreads
   Caption = "Threads and GTK"
   ClientHeight = 4500
   ClientLeft = 600
   ClientTop = 600
   ClientWidth = 6000
   ScaleHeight = 4500
   ScaleWidth = 6000
   StartUpPosition = 0
   Begin VB.GtkTimer Clock
      Enabled = 0
      Interval = 50
      Left = 5400
      Top = 200
   End
   Begin VB.GtkLabel Label1
      Caption = "Label"
      Height = 400
      Left = 200
      Top = 200
      Width = 4000
   End
   Begin VB.GtkTextBox Text1
      Height = 500
      Left = 200
      Top = 700
      Width = 2500
   End
   Begin VB.GtkCommandButton Command1
      Caption = "Push"
      Height = 500
      Index = 0
      Left = 200
      Top = 1400
      Width = 1500
   End
   Begin VB.GtkListBox List1
      Height = 1800
      Left = 3000
      Top = 700
      Width = 2500
   End
   Begin VB.GtkComboBox Combo1
      Height = 420
      Left = 3000
      Style = 2
      Top = 2800
      Width = 2500
   End
   Begin VB.GtkPictureBox Pic
      AutoRedraw = -1
      Height = 1200
      Left = 200
      Top = 2800
      Width = 2500
   End
   Begin VB.GtkMenu mnuOne
      Caption = "&One"
   End
   Begin VB.GtkMenu mnuAll
      Caption = "&All"
      Begin VB.GtkMenu mnuItem
         Caption = "&Item"
      End
      Begin VB.GtkMenu mnuUnder
         Caption = "&Under"
         Begin VB.GtkMenu mnuDeep
            Caption = "&Deep"
         End
      End
   End
End
Attribute VB_Name = "GThreads"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Changes As Long, Clicks As Long, Chosen As String

Private Sub GtkForm_Load()
    LoadThread = App.ThreadID
End Sub
Private Sub Text1_Change()
    EventThread = App.ThreadID
    SyncLock Gate
        Changes = Changes + 1
    End SyncLock
End Sub
Private Sub Command1_Click(Index As Integer)
    Clicks = Clicks + 1
End Sub
Private Sub mnuItem_Click()
    Chosen = Chosen & "item "
End Sub
Private Sub mnuUnder_Click()
    Chosen = Chosen & "under "
End Sub
Private Sub mnuDeep_Click()
    Chosen = Chosen & "deep "
End Sub
Private Sub Combo1_Click()
    Chosen = Chosen & "combo " & Combo1.ListIndex & " "
End Sub
Private Sub Clock_Timer()
    Ticks = Ticks + 1
End Sub
Public Function Sum(ByVal A As Long, B As Long) As Long
    OwnThread = App.ThreadID
    B = B + 1
    Sum = A + B
    Label1.Caption = "sum " & Sum
End Function
