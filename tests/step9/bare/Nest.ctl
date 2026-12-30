VERSION 5.00
Begin VB.UserControl Nest
   AutoRedraw      =   -1  'True
   BackStyle       =   0  'Transparent
   ClientHeight    =   1500
   ClientWidth     =   3000
   ScaleHeight     =   100
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   200
   Begin UbeBare.Ring Ring1
      Height          =   1500
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   1500
   End
   Begin VB.Label Label1
      BackStyle       =   0  'Transparent
      Caption         =   "a label"
      Height          =   240
      Left            =   1650
      TabIndex        =   1
      ToolTipText     =   "the label's tip"
      Top             =   150
      Width           =   900
   End
   Begin VB.Shape Shape1
      BackColor       =   &H0000FFFF&
      BackStyle       =   1  'Opaque
      Height          =   450
      Left            =   1650
      Shape           =   4  'Rounded Rectangle
      Top             =   900
      Width           =   1050
   End
   Begin VB.Timer Timer1
      Interval        =   100
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "Nest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
' Another control without a window on it, and what never has one. BackStyle 0 alone, without Windowless.
Public Event Click(ByVal On1 As String)
Private mTicks As Long

Private Sub UserControl_Initialize()
    FillStyle = 0: FillColor = vbCyan
    Circle (150, 45), 15
End Sub

Private Sub Timer1_Timer()
    mTicks = mTicks + 1
End Sub

Public Property Get Ticks() As Boolean
    Ticks = mTicks > 2
End Property

Public Property Get LabelText() As String
    LabelText = Label1.Caption
End Property

Public Property Let LabelText(ByVal NewText As String)
    Label1.Caption = NewText
End Property

Private Sub Ring1_Click()
    RaiseEvent Click("ring")
End Sub

Private Sub Label1_Click()
    RaiseEvent Click("label")
End Sub

Private Sub UserControl_Click()
    RaiseEvent Click("nest")
End Sub

' One with a window: not on such a control.
Public Function AddBox() As String
    On Error Resume Next
    Controls.Add "VB.TextBox", "Box1"
    AddBox = Err.Number & " " & Err.Description
End Function
