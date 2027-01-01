VERSION 5.00
Begin VB.Form FMix 
   Caption         =   "Mix"
   ClientHeight    =   1500
   ClientLeft      =   4500
   ClientTop       =   900
   ClientWidth     =   3300
   StartUpPosition =   0  'Manual
   Begin VB.Timer tmrTick 
      Interval        =   50
      Left            =   2700
      Top             =   120
   End
   Begin Mixes.Dial Dial1 
      Height          =   600
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1800
   End
End
Attribute VB_Name = "FMix"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public No As Long, Ticks As Long, Turns As Long

Private Sub Dial1_Turned(ByVal Value As String)
    Check gThread(No) = App.ThreadID, "the UserControl's event is on its form's thread"
    SyncLock gGate
        Turns = Turns + 1
    End SyncLock
    If gWay = "circle" Then If Value <> "" Then gGtk(1).Label1.Caption = "from the dial " & Value
End Sub

Private Sub tmrTick_Timer()
    Ticks = Ticks + 1
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Asked No, UnloadMode
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Gone No
End Sub
