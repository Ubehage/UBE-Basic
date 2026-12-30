VERSION 5.00
Begin VB.GtkForm GDrags
   Caption         =   "Drags of GTK"
   ClientHeight    =   5400
   ClientLeft      =   600
   ClientTop       =   1200
   ClientWidth     =   5400
   StartUpPosition =   0  'Manual'
   OLEDropMode     =   1
   Begin VB.GtkLabel Source
      Height          =   450
      Left            =   150
      Caption         =   "Drag me"
      BackColor       =   &H0080FFFF&
      Top             =   150
      Width           =   2000
   End
   Begin VB.GtkLabel Target
      Height          =   450
      Left            =   2700
      Caption         =   "Drop here"
      BackColor       =   &H0080FF80&
      OLEDropMode     =   1
      Top             =   150
      Width           =   2000
   End
   Begin VB.GtkTextBox Text1
      Height          =   480
      Left            =   150
      OLEDragMode     =   1
      OLEDropMode     =   2
      TabIndex        =   0
      Text            =   "one two three"
      Top             =   750
      Width           =   2400
   End
   Begin VB.GtkTextBox Text2
      Height          =   1200
      Left            =   2700
      MultiLine       =   -1
      OLEDragMode     =   1
      OLEDropMode     =   2
      TabIndex        =   1
      Top             =   750
      Width           =   2400
   End
   Begin VB.GtkListBox List1
      Height          =   1200
      Left            =   150
      OLEDragMode     =   1
      TabIndex        =   2
      Top             =   2100
      Width           =   2400
   End
   Begin VB.GtkComboBox Combo1
      Height          =   480
      Left            =   2700
      OLEDragMode     =   1
      TabIndex        =   3
      Text            =   "combo text"
      Top             =   2100
      Width           =   2400
   End
   Begin VB.GtkPictureBox Pic1
      Height          =   1500
      Left            =   150
      OLEDragMode     =   1
      OLEDropMode     =   2
      TabIndex        =   4
      Top             =   3600
      Width           =   1500
   End
   Begin VB.GtkCommandButton Command1
      Caption         =   "Push"
      Height          =   480
      Left            =   1800
      TabIndex        =   6
      Top             =   3600
      Width           =   750
   End
   Begin VB.GtkPictureBox Pic2
      Height          =   1500
      Left            =   2700
      OLEDragMode     =   1
      OLEDropMode     =   2
      TabIndex        =   5
      Top             =   3600
      Width           =   1500
   End
End
Attribute VB_Name = "GDrags"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public IsActive As Boolean

Private Sub GtkForm_Activate()
    IsActive = True
End Sub

Private Sub Source_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Source.OLEDrag
End Sub

Private Sub Source_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Source MouseUp"
End Sub

Private Sub Source_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    StartOf Data, AllowedEffects
End Sub

Private Sub Source_OLEGiveFeedback(Effect As Long, DefaultCursors As Boolean)
    Feed Effect, DefaultCursors
End Sub

Private Sub Source_OLESetData(Data As DataObject, DataFormat As Integer)
    Tell "Source OLESetData " & DataFormat
    Data.SetData "late", vbCFText
End Sub

Private Sub Source_OLECompleteDrag(Effect As Long)
    Completed "Source", Effect
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If PushDrags Then Command1.OLEDrag
End Sub

Private Sub Command1_Click()
    Tell "Command1 Click"
End Sub

Private Sub Command1_OLEStartDrag(Data As DataObject, AllowedEffects As Long)
    StartOf Data, AllowedEffects
End Sub

Private Sub Command1_OLECompleteDrag(Effect As Long)
    Completed "Command1", Effect
End Sub

Private Sub Target_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
    Over Data, Effect, Button, Shift, X, Y, State
End Sub

Private Sub Target_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dropped Data, Effect, Button, Shift, X, Y
End Sub

Private Sub Text1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Text1 MouseDown"
End Sub

Private Sub Text1_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Tell "Text1 MouseUp"
End Sub

Private Sub Text1_Click()
    Tell "Text1 Click"
End Sub

Private Sub Text1_Change()
    Tell "Text1 Change [" & Text1.Text & "]"
End Sub

Private Sub Text1_OLECompleteDrag(Effect As Long)
    Completed "Text1", Effect
End Sub

Private Sub Text2_Change()
    Tell "Text2 Change [" & Replace(Text2.Text, vbCrLf, "|") & "]"
End Sub

Private Sub Text2_OLECompleteDrag(Effect As Long)
    Completed "Text2", Effect
End Sub

Private Sub List1_Click()
    Tell "List1 Click " & List1.ListIndex
End Sub

Private Sub List1_OLECompleteDrag(Effect As Long)
    Completed "List1", Effect
End Sub

Private Sub Combo1_Change()
    Tell "Combo1 Change [" & Combo1.Text & "]"
End Sub

Private Sub Combo1_OLECompleteDrag(Effect As Long)
    Completed "Combo1", Effect
End Sub

Private Sub Pic1_OLECompleteDrag(Effect As Long)
    Completed "Pic1", Effect
End Sub

Private Sub Pic1_Change()
    Tell "Pic1 Change " & Pic1.Picture.Type
End Sub

Private Sub Pic2_Change()
    Tell "Pic2 Change " & Pic2.Picture.Type
End Sub

Private Sub GtkForm_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
    If State = 0 Then Tell "Form OLEDragOver " & Data.GetData(vbCFText)
    Effect = 0
End Sub
