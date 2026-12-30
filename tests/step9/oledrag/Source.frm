VERSION 5.00
Begin VB.Form Source
   Caption         =   "Source"
   ClientHeight    =   4500
   ClientLeft      =   150
   ClientTop       =   900
   ClientWidth     =   4500
   StartUpPosition =   0  'Manual
   Begin VB.PictureBox Pic
      AutoSize        =   -1  'True
      Height          =   960
      Left            =   150
      OLEDragMode     =   1  'Automatic
      Top             =   1200
      Width           =   960
   End
   Begin VB.TextBox Txt
      Height          =   300
      Left            =   150
      OLEDragMode     =   1  'Automatic
      TabIndex        =   0
      Top             =   750
      Width           =   3000
   End
   Begin VB.Label Lab
      BackColor       =   &H0000FFFF&
      Caption         =   "drag me"
      Height          =   450
      Left            =   150
      Top             =   150
      Width           =   1500
   End
End
Attribute VB_Name = "Source"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Lab_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Lab.OLEDrag
End Sub

Private Sub Lab_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    Fill Data, AllowedEffects
End Sub

Private Sub Lab_OLESetData(Data As DataObject, DataFormat As Integer)
    Ev "asked for " & DataFormat
    If DataFormat = vbCFText Then Data.SetData "late", vbCFText
    If DataFormat = vbCFDIB Then Data.SetData LoadPicture("U:\soft.png"), vbCFDIB
    If DataFormat = vbCFFiles Then Data.Files.Add "C:\late.txt"
End Sub

Private Sub Lab_OLECompleteDrag(Effect As Long)
    Ev "complete(" & Effect & ")"
End Sub

Private Sub Txt_OLECompleteDrag(Effect As Long)
    Ev "complete(" & Effect & ")"
End Sub

Private Sub Txt_Change()
    Ev "Txt.change"
End Sub

Private Sub Pic_OLECompleteDrag(Effect As Long)
    Ev "complete(" & Effect & ")"
End Sub

Private Sub Pic_Change()
    Ev "Pic.change"
End Sub
