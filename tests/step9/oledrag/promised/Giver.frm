VERSION 5.00
Begin VB.Form Giver
   Caption         =   "Giver"
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   StartUpPosition =   0  'Manual
   Begin VB.Label Src
      BackColor       =   &H0080FFFF&
      Caption         =   "drag this"
      Height          =   1500
      Left            =   300
      Top             =   300
      Width           =   2400
   End
End
Attribute VB_Name = "Giver"
Attribute VB_PredeclaredId = True
Option Explicit

Private Sub Form_Load()
    Me.Move 50 * Screen.TwipsPerPixelX, 60 * Screen.TwipsPerPixelY
End Sub

Private Sub Src_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Src.OLEDrag
End Sub

Private Sub Src_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    Data.SetData , vbCFBitmap
    AllowedEffects = vbDropEffectCopy
    Say "start"
End Sub

Private Sub Src_OLESetData(Data As DataObject, DataFormat As Integer)
    Say "asked for " & DataFormat
    Data.SetData LoadPicture(Trim$(Command$)), DataFormat
End Sub

Private Sub Src_OLECompleteDrag(Effect As Long)
    Say "complete " & Effect
End Sub
