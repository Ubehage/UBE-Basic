VERSION 5.00
Begin VB.GtkForm GMix
   Caption = "GTK"
   ClientHeight = 1500
   ClientLeft = 300
   ClientTop = 900
   ClientWidth = 3300
   StartUpPosition = 0
   Begin VB.GtkTimer tmrTick
      Interval = 50
      Left = 2700
      Top = 120
   End
   Begin VB.GtkLabel Label1
      Caption = "Label"
      Height = 300
      Left = 120
      Top = 60
      Width = 2400
   End
   Begin VB.GtkTextBox Text1
      Height = 400
      Left = 120
      Top = 400
      Width = 1500
   End
   Begin VB.GtkPictureBox Pic
      Height = 500
      Left = 120
      Top = 900
      Width = 2400
   End
End
Attribute VB_Name = "GMix"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public No As Long, Ticks As Long, Changes As Long, Paints As Long

Private Sub Text1_Change()
    Check gThread(No) = App.ThreadID, "Change is on the GtkForm's thread"
    SyncLock gGate
        Changes = Changes + 1
    End SyncLock
    If gWay = "circle" Then If Text1.Text <> "" Then gOwn(2).Dial1.Value = "from GTK " & Text1.Text
End Sub

Private Sub Pic_Paint()
    Check gThread(No) = App.ThreadID, "Paint is on the GtkForm's thread"
    Check gHolds = 0, "Paint does not come while its thread waits in a SyncLock"
    Paints = Paints + 1
    Pic.Line (0, 0)-(Pic.ScaleWidth, Pic.ScaleHeight), IIf(Paints Mod 2, vbBlue, vbRed), BF
End Sub

Private Sub tmrTick_Timer()
    Ticks = Ticks + 1
End Sub

Private Sub GtkForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Asked No, UnloadMode
    If gRefuse <> 0 And No = 3 Then Cancel = True
End Sub

Private Sub GtkForm_Unload(Cancel As Integer)
    Gone No
End Sub
