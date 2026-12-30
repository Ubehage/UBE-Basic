VERSION 5.00
Begin VB.Form AskBox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "UBE"
   ClientHeight    =   1800
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Answer 
      Height          =   345
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   5520
   End
   Begin VB.CommandButton Choice 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   390
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   1380
   End
   Begin VB.CommandButton Choice 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   390
      Index           =   1
      Left            =   1710
      TabIndex        =   3
      Top             =   1200
      Width           =   1380
   End
   Begin VB.Label Words 
      AutoSize        =   -1  'True
      Height          =   240
      Left            =   240
      TabIndex        =   1
      Top             =   240
      UseMnemonic     =   0   'False
      Width           =   4800
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "AskBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A question for a line of text (InputBox in Looks.bas).
Option Explicit

Private mAnswer As Long

Public Function AskText(ByVal Text As String, ByVal Title As String, ByVal Default As String) As String
    Dim k As Long, w As Single
    Caption = Title
    Dress Me
    Font.Name = UiFace: Font.Size = UiPoints
    w = TextWidth(Text) + 60
    If w < 2 * Choice(0).Width + 90 Then w = 2 * Choice(0).Width + 90
    If w > 5000 Then w = 5000
    Words.Width = w
    Words.Caption = Text
    Answer.Move Words.Left, Words.Top + Words.Height + 90, w
    Answer.Text = Default
    Answer.SelLength = Len(Default)
    Width = Width - ScaleWidth + w + 2 * Words.Left
    For k = 0 To 1
        Choice(k).Move Words.Left + w - (2 - k) * Choice(k).Width - (1 - k) * 90, Answer.Top + Answer.Height + 270
    Next
    Height = Height - ScaleHeight + Choice(0).Top + Choice(0).Height + 210
    Show vbModal, Asker()
    If mAnswer = 1 Then AskText = Answer.Text
End Function

Private Sub Choice_Click(Index As Integer)
    On Error GoTo Fault
    If Index = 0 Then mAnswer = 1
    Hide
    Exit Sub
Fault:
    Oops "Choice_Click"
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode <> vbFormControlMenu Then Exit Sub
    Cancel = True
    Hide
End Sub
