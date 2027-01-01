VERSION 5.00
Begin VB.Form FAsk
   Caption = "O2 ask"
   ClientWidth = 3600
   ClientHeight = 1500
   StartUpPosition = 0
   Begin VB.CommandButton cmdOk
      Left = 120
      Top = 120
      Width = 1500
      Height = 400
      TabIndex = 0
      Caption = "Ok"
   End
   Begin VB.Label lblAsk
      Left = 120
      Top = 700
      Width = 3300
      Height = 300
      TabIndex = 1
      Caption = "-"
   End
End
Attribute VB_Name = "FAsk"
Attribute VB_PredeclaredId = True
Option Explicit
Public Key1 As Object, LoadedBy As Long, ClickedBy As Long, Inside As Long
Private Sub Form_Load()
    LoadedBy = App.ThreadID
End Sub
Private Sub cmdOk_Click()
    ClickedBy = App.ThreadID
    If Not Key1 Is Nothing Then
        SyncLock Key1
            Inside = Inside + 1
        End SyncLock
    End If
    Hide
    Inside = Inside + 10
End Sub
