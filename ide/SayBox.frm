VERSION 5.00
Begin VB.Form SayBox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "UBE"
   ClientHeight    =   1800
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Sign 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   240
      ScaleMode       =   3  'Pixel
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   240
      Width           =   495
   End
   Begin VB.TextBox Answer 
      Height          =   345
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Visible         =   0   'False
      Width           =   5520
   End
   Begin VB.CommandButton Choice 
      Height          =   390
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   1380
   End
   Begin VB.CommandButton Choice 
      Height          =   390
      Index           =   1
      Left            =   1710
      TabIndex        =   3
      Top             =   1200
      Width           =   1380
   End
   Begin VB.CommandButton Choice 
      Height          =   390
      Index           =   2
      Left            =   3180
      TabIndex        =   4
      Top             =   1200
      Width           =   1380
   End
   Begin VB.Label Words 
      AutoSize        =   -1  'True
      Height          =   240
      Left            =   960
      TabIndex        =   0
      Top             =   240
      UseMnemonic     =   0   'False
      Width           =   4800
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "SayBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A message in the dark theme, and a question for a line of text (Looks.bas).
Option Explicit

Private mCodes(0 To 2) As Long, mCount As Long, mLeaves As Long, mAnswer As Long

Public Function Say(ByVal Text As String, ByVal Buttons As Long, ByVal Title As String) As Long
    Dim which As Long
    Caption = Title
    Dress Me
    Select Case Buttons And 15
    Case vbOKCancel: Take "OK|Cancel", "1|2"
    Case vbAbortRetryIgnore: Take "&Abort|&Retry|&Ignore", "3|4|5"
    Case vbYesNoCancel: Take "&Yes|&No|Cancel", "6|7|2"
    Case vbYesNo: Take "&Yes|&No", "6|7"
    Case vbRetryCancel: Take "&Retry|Cancel", "4|2"
    Case Else: Take "OK", "1"
    End Select
    which = Buttons And &H70
    If which = 0 Then
        Sign.Visible = False
        Words.Left = Sign.Left
    Else
        Sign.BackColor = BackColor
        DrawSign which
    End If
    PutText Text, 6000, which <> 0
    PlaceAll Larger(Words.Top + Words.Height, IIf(which <> 0, Sign.Top + Sign.Height, 0))
    which = (Buttons And &H300) \ 256
    If which >= mCount Then which = 0
    Choice(which).Default = True
    Choice(which).TabIndex = 0
    Show vbModal, Asker()
    Say = IIf(mAnswer = 0, mLeaves, mAnswer)
End Function

Public Function AskText(ByVal Text As String, ByVal Title As String, ByVal Default As String) As String
    Caption = Title
    Dress Me
    Take "OK|Cancel", "1|2"
    Sign.Visible = False
    Words.Left = Sign.Left
    PutText Text, 5000, False
    Answer.Top = Words.Top + Words.Height + 90
    Answer.Width = Words.Width
    Answer.Visible = True
    Answer.Text = Default
    Answer.SelLength = Len(Default)
    Answer.TabIndex = 0
    Choice(0).Default = True
    PlaceAll Answer.Top + Answer.Height
    Show vbModal, Asker()
    If mAnswer = 1 Then AskText = Answer.Text
End Function

Private Function Larger(ByVal A As Single, ByVal B As Single) As Single
    Larger = IIf(A > B, A, B)
End Function

Private Sub Take(ByVal Names As String, ByVal Codes As String)
    Dim w() As String, k As Long
    w = Split(Names, "|")
    mCount = UBound(w) + 1
    For k = 0 To 2
        Choice(k).Visible = k < mCount
        If k < mCount Then Choice(k).Caption = w(k): mCodes(k) = Val(Split(Codes, "|")(k))
    Next
    If mCount = 1 Then mLeaves = mCodes(0): Choice(0).Cancel = True
    For k = 0 To mCount - 1
        If mCodes(k) = vbCancel Then mLeaves = vbCancel: Choice(k).Cancel = True
    Next
End Sub

' As wide as the longest line needs, up to Widest.
Private Sub PutText(ByVal Text As String, ByVal Widest As Single, ByVal BesideSign As Boolean)
    Dim s As Variant, w As Single
    Font.Name = UiFace: Font.Size = UiPoints
    For Each s In Split(Text, vbCrLf)
        w = Larger(w, TextWidth(s) + 60)
    Next
    w = Larger(w, mCount * 1470 - 90 - (Words.Left - Sign.Left))
    w = Larger(w, 2500)
    If w > Widest Then w = Widest
    Words.Width = w
    Words.Caption = Text
    ' (one line stands in the middle of the sign)
    If BesideSign And Words.Height < Sign.Height Then Words.Top = Sign.Top + (Sign.Height - Words.Height) / 2
End Sub

Private Sub PlaceAll(ByVal Bottom As Single)
    Dim k As Long, x As Single
    Width = Width - ScaleWidth + Words.Left + Words.Width + 240
    x = ScaleWidth - 240
    For k = mCount - 1 To 0 Step -1
        x = x - Choice(k).Width
        Choice(k).Move x, Bottom + 270
        x = x - 90
    Next
    Height = Height - ScaleHeight + Bottom + 270 + Choice(0).Height + 210
End Sub

' 16 a mistake, 32 a question, 48 a warning, 64 a note.
Private Sub DrawSign(ByVal Which As Long)
    Dim m As Long, s As String
    m = Sign.ScaleWidth \ 2
    s = Choose(Which \ 16, ChrW$(215), "?", "!", "i")
    Sign.FillStyle = 0
    Sign.FillColor = IconTint(Choose(Which \ 16, 3, 2, 4, 2))
    Sign.Circle (m, m), m - 1, Sign.FillColor
    Sign.ForeColor = IIf(Which = 48, RGB(30, 34, 39), vbWhite)
    Sign.Font.Name = UiFace: Sign.Font.Size = 14: Sign.Font.Bold = True
    Sign.CurrentX = (Sign.ScaleWidth - Sign.TextWidth(s)) \ 2: Sign.CurrentY = (Sign.ScaleHeight - Sign.TextHeight(s)) \ 2
    Sign.Print s
End Sub

Private Sub Choice_Click(Index As Integer)
    On Error GoTo Fault
    mAnswer = mCodes(Index)
    Hide
    Exit Sub
Fault:
    Oops "Choice_Click"
End Sub

' The letter of a button, also without Alt.
Private Sub Form_KeyPress(KeyAscii As Integer)
    Dim k As Long
    On Error GoTo Fault
    If Answer.Visible Then Exit Sub
    For k = 0 To mCount - 1
        If InStr(1, Choice(k).Caption, "&" & Chr$(KeyAscii), vbTextCompare) > 0 Then mAnswer = mCodes(k): KeyAscii = 0: Hide: Exit Sub
    Next
    Exit Sub
Fault:
    Oops "Form_KeyPress"
End Sub

' The cross does not answer a question that has only Yes and No.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode <> vbFormControlMenu Then Exit Sub
    Cancel = True
    If mLeaves <> 0 Then Hide
End Sub
