VERSION 5.00
Begin VB.Form ColorBox
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Define Color"
   ClientHeight    =   4110
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5100
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4110
   ScaleWidth      =   5100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Field
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1920
      Left            =   180
      ScaleHeight     =   128
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   276
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   180
      Width           =   4140
      Begin VB.Shape Mark
         Height          =   135
         Left            =   0
         Shape           =   3  'Circle
         Top             =   0
         Width           =   135
      End
   End
   Begin VB.PictureBox Bar
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'None
      Height          =   1920
      Left            =   4500
      ScaleHeight     =   128
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   28
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   180
      Width           =   420
      Begin VB.Shape Level
         FillColor       =   &H00FFFFFF&
         FillStyle       =   0  'Solid
         Height          =   60
         Left            =   0
         Top             =   0
         Width           =   420
      End
   End
   Begin VB.PictureBox Sample
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   1185
      Left            =   180
      ScaleHeight     =   1185
      ScaleWidth      =   1080
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   2280
      Width           =   1080
   End
   Begin VB.Label Label1
      Caption         =   "&Hue:"
      Height          =   240
      Index           =   0
      Left            =   1440
      TabIndex        =   3
      Top             =   2325
      Width           =   1050
   End
   Begin VB.TextBox Part
      Height          =   345
      Index           =   0
      Left            =   2520
      MaxLength       =   3
      TabIndex        =   4
      Top             =   2280
      Width           =   660
   End
   Begin VB.Label Label1
      Caption         =   "&Saturation:"
      Height          =   240
      Index           =   1
      Left            =   1440
      TabIndex        =   5
      Top             =   2745
      Width           =   1050
   End
   Begin VB.TextBox Part
      Height          =   345
      Index           =   1
      Left            =   2520
      MaxLength       =   3
      TabIndex        =   6
      Top             =   2700
      Width           =   660
   End
   Begin VB.Label Label1
      Caption         =   "&Luminance:"
      Height          =   240
      Index           =   2
      Left            =   1440
      TabIndex        =   7
      Top             =   3165
      Width           =   1050
   End
   Begin VB.TextBox Part
      Height          =   345
      Index           =   2
      Left            =   2520
      MaxLength       =   3
      TabIndex        =   8
      Top             =   3120
      Width           =   660
   End
   Begin VB.Label Label1
      Caption         =   "&Red:"
      Height          =   240
      Index           =   3
      Left            =   3360
      TabIndex        =   9
      Top             =   2325
      Width           =   870
   End
   Begin VB.TextBox Part
      Height          =   345
      Index           =   3
      Left            =   4260
      MaxLength       =   3
      TabIndex        =   10
      Top             =   2280
      Width           =   660
   End
   Begin VB.Label Label1
      Caption         =   "&Green:"
      Height          =   240
      Index           =   4
      Left            =   3360
      TabIndex        =   11
      Top             =   2745
      Width           =   870
   End
   Begin VB.TextBox Part
      Height          =   345
      Index           =   4
      Left            =   4260
      MaxLength       =   3
      TabIndex        =   12
      Top             =   2700
      Width           =   660
   End
   Begin VB.Label Label1
      Caption         =   "&Blue:"
      Height          =   240
      Index           =   5
      Left            =   3360
      TabIndex        =   13
      Top             =   3165
      Width           =   870
   End
   Begin VB.TextBox Part
      Height          =   345
      Index           =   5
      Left            =   4260
      MaxLength       =   3
      TabIndex        =   14
      Top             =   3120
      Width           =   660
   End
   Begin VB.CommandButton TakeIt
      Caption         =   "&Add Color"
      Default         =   -1  'True
      Height          =   390
      Left            =   2040
      TabIndex        =   15
      Top             =   3570
      Width           =   1380
   End
   Begin VB.CommandButton LeaveIt
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   390
      Left            =   3540
      TabIndex        =   16
      Top             =   3570
      Width           =   1380
   End
End
Attribute VB_Name = "ColorBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' "Define Color": a right click on one of the palette's own boxes, as in VB6.
Option Explicit

Private Const MOST As Long = 240
Private mTaken As Boolean, mFills As Boolean
Private mHue As Long, mSat As Long, mLum As Long, mColor As Long

' True: Color is the one that was made.
Public Function Ask(ByRef Color As Long) As Boolean
    mTaken = False
    Dress Me
    mColor = Color
    HueOf Color, mHue, mSat, mLum
    DrawField
    ShowAll -1
    Show vbModal, MainWindow
    If mTaken Then Color = mColor
    Ask = mTaken
End Function

' Across: the hue; up: the saturation.
Private Sub DrawField()
    Dim x As Long, y As Long, s As Long, w As Long, h As Long
    s = Dp(3): w = Field.ScaleWidth: h = Field.ScaleHeight
    For x = 0 To w - 1 Step s
        For y = 0 To h - 1 Step s
            Field.Line (x, y)-(x + s - 1, y + s - 1), ColorOf((x + s \ 2) * MOST \ w, MOST - y * MOST \ h, MOST \ 2), BF
        Next
    Next
End Sub

' The colour and its numbers; Typed: the box that the user writes in, which is left alone.
Private Sub ShowAll(ByVal Typed As Long)
    Dim k As Long, y As Long, h As Long
    h = Bar.ScaleHeight
    For y = 0 To h - 1
        Bar.Line (0, y)-(Bar.ScaleWidth, y), ColorOf(mHue, mSat, MOST - y * MOST \ h)
    Next
    Level.Move 0, (MOST - mLum) * (h - Level.Height) \ MOST, Bar.ScaleWidth
    Mark.Move mHue * Field.ScaleWidth \ MOST - Mark.Width \ 2, (MOST - mSat) * Field.ScaleHeight \ MOST - Mark.Height \ 2
    Sample.BackColor = mColor
    mFills = True
    For k = 0 To 5
        If k <> Typed Then Part(k).Text = CStr(Choose(k + 1, mHue, mSat, mLum, mColor And 255, mColor \ 256 And 255, mColor \ 65536 And 255))
    Next
    mFills = False
End Sub

Private Function Within(ByVal V As Double, ByVal Top As Long) As Long
    If V < 0 Then V = 0
    If V > Top Then V = Top
    Within = V
End Function

Private Sub Part_Change(Index As Integer)
    On Error GoTo Fault
    If mFills Then Exit Sub
    If Index < 3 Then
        mHue = Within(Val(Part(0).Text), MOST): mSat = Within(Val(Part(1).Text), MOST): mLum = Within(Val(Part(2).Text), MOST)
        mColor = ColorOf(mHue, mSat, mLum)
    Else
        mColor = RGB(Within(Val(Part(3).Text), 255), Within(Val(Part(4).Text), 255), Within(Val(Part(5).Text), 255))
        HueOf mColor, mHue, mSat, mLum
    End If
    ShowAll Index
    Exit Sub
Fault:
    mFills = False
    Oops "Part_Change"
End Sub

Private Sub Part_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii >= 32 And (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

Private Sub Part_GotFocus(Index As Integer)
    On Error GoTo Fault
    Part(Index).SelStart = 0: Part(Index).SelLength = 3
    Exit Sub
Fault:
    Oops "Part_GotFocus"
End Sub

' (a number above the most, or none, is shown as what it counts for)
Private Sub Part_LostFocus(Index As Integer)
    On Error GoTo Fault
    ShowAll -1
    Exit Sub
Fault:
    mFills = False
    Oops "Part_LostFocus"
End Sub

Private Sub Field_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If Button <> 1 Then Exit Sub
    mHue = Within(X * MOST / Field.ScaleWidth, MOST - 1)
    mSat = Within(MOST - Y * MOST / Field.ScaleHeight, MOST)
    mColor = ColorOf(mHue, mSat, mLum)
    ShowAll -1
    Exit Sub
Fault:
    mFills = False
    Oops "Field_MouseDown"
End Sub

Private Sub Field_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then Field_MouseDown Button, Shift, X, Y
End Sub

Private Sub Bar_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If Button <> 1 Then Exit Sub
    mLum = Within(MOST - Y * MOST / Bar.ScaleHeight, MOST)
    mColor = ColorOf(mHue, mSat, mLum)
    ShowAll -1
    Exit Sub
Fault:
    mFills = False
    Oops "Bar_MouseDown"
End Sub

Private Sub Bar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 1 Then Bar_MouseDown Button, Shift, X, Y
End Sub

Private Sub Form_Activate()
    On Error GoTo Fault
    Part(0).SetFocus
    Exit Sub
Fault:
    Oops "Form_Activate"
End Sub

Private Sub TakeIt_Click()
    On Error GoTo Fault
    mTaken = True
    Hide
    Exit Sub
Fault:
    Oops "TakeIt_Click"
End Sub

Private Sub LeaveIt_Click()
    On Error GoTo Fault
    Hide
    Exit Sub
Fault:
    Oops "LeaveIt_Click"
End Sub
