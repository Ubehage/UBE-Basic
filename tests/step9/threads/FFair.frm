VERSION 5.00
Begin VB.Form FFair 
   Caption         =   "Fair"
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   3600
   ScaleHeight     =   1500
   ScaleWidth      =   3600
   Begin VB.PictureBox Pic 
      Height          =   600
      Left            =   300
      TabIndex        =   0
      Top             =   300
      Width           =   1500
   End
   Begin VB.Timer Clock 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   2400
      Top             =   300
   End
End
Attribute VB_Name = "FFair"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mBegan As Double

Private Sub Clock_Timer()
    If mBegan = 0 Then mBegan = Timer
    Ticks = Ticks + 1
    Pic.Refresh
    Pic.Cls
    If Timer - mBegan > 2 Then Clock.Enabled = False: Unload Me
End Sub

Public Sub Slow()
    Dim x As Double
    x = Timer
    Do While Timer - x < 0.012: Loop
End Sub

Private Sub Pic_Paint()
    Paints = Paints + 1
    Pic.Line (0, 0)-(Pic.ScaleWidth, (Paints Mod 20) * 30)
End Sub
