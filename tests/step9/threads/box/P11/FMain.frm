VERSION 5.00
Begin VB.Form FMain
   Caption = "P11 user controls"
   ClientWidth = 4500
   ClientHeight = 3000
   StartUpPosition = 2
   Begin Boxed.Bar barA
      Left = 120
      Top = 120
      Width = 4000
      Height = 300
      TabIndex = 0
   End
   Begin Boxed.Bar barB
      Left = 120
      Top = 600
      Width = 4000
      Height = 300
      TabIndex = 1
   End
   Begin Boxed.Bar barC
      Left = 120
      Top = 1080
      Width = 4000
      Height = 300
      TabIndex = 2
   End
   Begin VB.Label lblA
      Left = 120
      Top = 1600
      Width = 4000
      Height = 300
      TabIndex = 3
      Caption = ""
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub barA_Changed(ByVal V As Long)
    Got 1, V
End Sub
Private Sub barB_Changed(ByVal V As Long)
    Got 2, V
End Sub
Private Sub barC_Changed(ByVal V As Long)
    Got 3, V
End Sub
Private Sub barA_Tick()
    AtomicAdd Ticks, 1
    Check App.ThreadID = MainID, "Tick on the forms' thread"
End Sub
Private Sub Got(ByVal No As Long, ByVal V As Long)
    AtomicAdd Events, 1
    If App.ThreadID <> MainID Then AtomicAdd Elsewhere, 1
    lblA.Caption = No & " " & V
End Sub
