VERSION 5.00
Begin VB.UserControl Glass
   BackStyle       =   0  'Transparent
   ClientHeight    =   1500
   ClientWidth     =   3000
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   200
   Begin VB.Label Label1
      BackStyle       =   0  'Transparent
      Caption         =   "glass"
      Height          =   240
      Left            =   1500
      TabIndex        =   0
      Top             =   75
      Width           =   900
   End
End
Attribute VB_Name = "Glass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
' BackStyle 0 without Windowless: it has a window, and what is behind it shows where nothing is drawn.
Public Event Click(ByVal On1 As String)
Private mSeen As LongPtr
Private mPaints As Long
Private mColor As Long
Private WithEvents mBox As VB.TextBox

Private Sub UserControl_Initialize()
    mColor = vbBlue
End Sub

Private Sub UserControl_Paint()
    mSeen = hWnd
    mPaints = mPaints + 1
    FillStyle = 0: FillColor = mColor
    Circle (50, 50), 40, vbBlack
    FillStyle = 1
End Sub

' The window that Paint saw, and that it is the one now.
Public Property Get Handle() As String
    If mSeen = 0 Then Handle = "none" Else Handle = IIf(mSeen = hWnd, "same", "another")
End Property

Public Property Get Window() As LongPtr
    Window = mSeen
End Property

Public Property Get Paints() As Long
    Paints = mPaints
End Property

Public Property Get Color() As Long
    Color = mColor
End Property

Public Property Let Color(ByVal NewColor As Long)
    mColor = NewColor
    Refresh
End Property

Public Property Get LabelText() As String
    LabelText = Label1.Caption
End Property

Public Property Let LabelText(ByVal NewText As String)
    Label1.Caption = NewText
End Property

' A constituent with a window, made now.
Public Function AddBox() As String
    On Error GoTo Failed
    Set mBox = Controls.Add("VB.TextBox", "Box1")
    mBox.Move 100, 60, 90, 20
    mBox.Text = "added"
    mBox.Visible = True
    AddBox = "added"
    Exit Function
Failed:
    AddBox = Err.Number & " " & Err.Description
End Function

Public Property Get BoxText() As String
    BoxText = mBox.Text
End Property

Public Sub MoveBox(ByVal X As Long, ByVal Y As Long)
    mBox.Move X, Y
End Sub

' Outside Paint: until it is painted the next time.
Public Sub Mark()
    Line (100, 40)-(140, 50), vbRed, BF
End Sub

Private Sub mBox_Click()
    RaiseEvent Click("box")
End Sub

Private Sub Label1_Click()
    RaiseEvent Click("label")
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click("glass")
End Sub

Private Sub UserControl_HitTest(X As Single, Y As Single, HitResult As Integer)
    ' (the left half of the disc)
    If X < 50 Then If (X - 50) ^ 2 + (Y - 50) ^ 2 < 1600 Then HitResult = vbHitResultHit
End Sub
