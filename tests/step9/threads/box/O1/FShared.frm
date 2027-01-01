VERSION 5.00
Begin VB.Form FShared
   Caption = "shared"
   ClientWidth = 3600
   ClientHeight = 1800
   StartUpPosition = 0
   ClientLeft = 300
   ClientTop = 600
   Begin VB.Label lblA
      Left = 120
      Top = 120
      Width = 3300
      Height = 300
      TabIndex = 0
      Caption = "first"
   End
   Begin VB.TextBox txtA
      Left = 120
      Top = 480
      Width = 3300
      Height = 330
      TabIndex = 1
      Text = ""
   End
   Begin VB.CommandButton cmdA
      Left = 120
      Top = 900
      Width = 1500
      Height = 400
      TabIndex = 2
      Caption = "Press"
   End
   Begin VB.Timer tmrA
      Left = 1700
      Top = 900
      Interval = 50
   End
End
Attribute VB_Name = "FShared"
Attribute VB_PredeclaredId = True
Option Explicit
Public Loads As Long, LoadedBy As Long, Changes As Long, ChangedBy As Long, ClickedBy As Long, Ticks As Long, TickedBy As Long, Gone As Long, GoneBy As Long
Private Sub Form_Load()
    AtomicAdd Loads, 1
    LoadedBy = App.ThreadID
End Sub
Private Sub txtA_Change()
    Changes = Changes + 1
    ChangedBy = App.ThreadID
End Sub
Private Sub cmdA_Click()
    ClickedBy = App.ThreadID
End Sub
Private Sub tmrA_Timer()
    Ticks = Ticks + 1
    TickedBy = App.ThreadID
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Gone = Gone + 1
    GoneBy = App.ThreadID
End Sub
Public Function WhereAmI(ByVal Text As String) As Long
    lblA.Caption = Text
    WhereAmI = App.ThreadID
End Function
