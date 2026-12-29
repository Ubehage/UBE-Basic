VERSION 5.00
Begin VB.Form WinF
   ClientHeight    =   3000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4500
   BorderStyle     =   0
   StartUpPosition =   0  'Manual
   Begin VB.PictureBox Pic
      Height          =   900
      Left            =   0
      OLEDropMode     =   2
      Top             =   1500
      Width           =   900
   End
   Begin VB.TextBox Txt
      Height          =   300
      Left            =   0
      OLEDropMode     =   2
      Text            =   "abcdef"
      Top             =   750
      Width           =   3000
   End
   Begin VB.Label Lab
      Caption         =   "here"
      Height          =   450
      Left            =   0
      OLEDropMode     =   1
      Top             =   0
      Width           =   1500
   End
End
Attribute VB_Name = "WinF"
Attribute VB_PredeclaredId = True
Option Explicit
Private Sub Form_Load(): Say "load": End Sub
Private Sub Lab_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
    Say "over " & Effect & " " & Button & " " & Shift & " " & X & "," & Y & " " & State
    If State <> 1 Then Effect = 1
End Sub
Private Sub Lab_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Long
    On Error Resume Next
    Say "drop " & Effect & " " & Button & " " & Shift & " " & X & "," & Y
    For i = 1 To 16: If Data.GetFormat(i) Then Say " has " & i
    Next
    Say " text " & Data.GetData(1): Say " error " & Err.Number: Err.Clear
    Say " rtf " & Data.GetData(vbCFRTF): Say " error " & Err.Number: Err.Clear
    For i = 1 To Data.Files.Count: Say " file " & Data.Files(i): Next
    Say " error " & Err.Number: Err.Clear
    Say " pic " & Data.GetData(8).Width: Say " error " & Err.Number: Err.Clear
    Say " wmf " & Data.GetData(3).Type & " " & Data.GetData(3).Width: Say " error " & Err.Number: Err.Clear
    Effect = 2
End Sub
Private Sub Txt_Change(): Say "change " & Txt.Text: End Sub
Private Sub Pic_Change(): Say "pic change " & Pic.Picture.Width: End Sub
