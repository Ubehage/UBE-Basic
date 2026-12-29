VERSION 5.00
Begin VB.UserControl Pair
   ClientHeight    =   1800
   ClientWidth     =   3600
   ScaleHeight     =   1800
   ScaleWidth      =   3600
   Begin UbeKnobs.Knob Knob1
      Height          =   1335
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   2355
      Value           =   20
      Caption         =   "Inside"
   End
   Begin VB.CommandButton OkButton
      Caption         =   "&Fine"
      Default         =   -1  'True
      Height          =   375
      Left            =   2520
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton NoButton
      Cancel          =   -1  'True
      Caption         =   "&No"
      Height          =   375
      Left            =   2520
      TabIndex        =   2
      Top             =   600
      Width           =   975
   End
End
Attribute VB_Name = "Pair"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' A control with another one of this library on it.
Option Explicit
Private mFines As Long, mNoes As Long, mLast As String

Public Property Get State() As String
    State = Knob1.Caption & " " & Knob1.Value & " " & mFines & " " & mNoes & " " & mLast
End Property

Public Sub Turn(ByVal Value As Long)
    Knob1.Value = Value
End Sub

Private Sub Knob1_Changed(ByVal OldValue As Long, NewValue As Long)
    mLast = OldValue & ">" & NewValue
End Sub

Private Sub OkButton_Click()
    mFines = mFines + 1
End Sub

Private Sub NoButton_Click()
    mNoes = mNoes + 1
End Sub
