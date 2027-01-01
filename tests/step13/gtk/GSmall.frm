VERSION 5.00
Begin VB.GtkForm GSmall
   Caption = "Small"
   ClientHeight = 1500
   ClientLeft = 7500
   ClientTop = 1500
   ClientWidth = 3000
   ScaleHeight = 1500
   ScaleWidth = 3000
   StartUpPosition = 0
   Begin VB.GtkTextBox Text1
      Height = 500
      Left = 200
      Top = 200
      Width = 2500
   End
   Begin VB.GtkTimer Clock
      Interval = 50
      Left = 200
      Top = 900
   End
End
Attribute VB_Name = "GSmall"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Changes As Long, CloseAt As Long, MyTicks As Long

Private Sub GtkForm_Load()
    LoadThread = App.ThreadID
End Sub
Private Sub Text1_Change()
    Changes = Changes + 1
End Sub
Private Sub Clock_Timer()
    TickThread = App.ThreadID
    Ticks = Ticks + 1
    MyTicks = MyTicks + 1
    If CloseAt > 0 And MyTicks >= CloseAt Then Unload Me
End Sub
