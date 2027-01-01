VERSION 5.00
Begin VB.Form FMain
   Caption = "P02 progress"
   ClientWidth = 4500
   ClientHeight = 2400
   StartUpPosition = 2
   Begin VB.Label lblNow
      Left = 120
      Top = 120
      Width = 4000
      Height = 300
      TabIndex = 0
      Caption = "-"
   End
   Begin VB.PictureBox picBar
      Left = 120
      Top = 480
      Width = 4200
      Height = 300
      TabIndex = 1
      AutoRedraw = -1
   End
   Begin VB.CommandButton cmdGo
      Left = 120
      Top = 1200
      Width = 1500
      Height = 450
      TabIndex = 2
      Caption = "Start"
   End
   Begin VB.CommandButton cmdStop
      Left = 1800
      Top = 1200
      Width = 1500
      Height = 450
      TabIndex = 3
      Caption = "Cancel"
      Enabled = 0
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private mJob As Thread, mStop As Long
Public Unloads As Long
Private Sub cmdGo_Click()
    cmdGo.Enabled = False: cmdStop.Enabled = True
    AtomicExchange mStop, 0
    Set mJob = CallNew Work()
End Sub
Private Sub cmdStop_Click()
    AtomicExchange mStop, 1
End Sub
Public Sub Work()
    Dim i As Long
    AtomicExchange Ended, 0
    For i = 1 To 100000
        lblNow.Caption = "Step " & i
        picBar.Line (0, 0)-(picBar.ScaleWidth * (i Mod 100) / 100, picBar.ScaleHeight), vbBlue, BF
        AtomicExchange Step1, i
        Burn 5
        If AtomicAdd(mStop, 0) = 1 Then Exit For
    Next i
    cmdStop.Enabled = False: cmdGo.Enabled = True
    AtomicExchange Ended, 1
End Sub
Private Sub Form_Unload(Cancel As Integer)
    AtomicExchange mStop, 1
    If Not mJob Is Nothing Then mJob.Wait
    Check AtomicAdd(Ended, 0) = 1, "worker ended before the form was gone"
    Unloads = Unloads + 1
End Sub
