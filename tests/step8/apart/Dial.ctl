VERSION 5.00
Begin VB.UserControl Dial 
   BackColor       =   &H00FFE0C0&
   ClientHeight    =   900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   ScaleHeight     =   900
   ScaleWidth      =   2400
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   1800
      Top             =   480
   End
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   60
      TabIndex        =   0
      Top             =   480
      Width           =   1500
   End
End
Attribute VB_Name = "Dial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' What it shows and counts comes from module variables. Twin.vbp has two on each of its forms.
Option Explicit
Public Event Turned(ByVal By As Long, ByVal Thread As Long)
Private mValue As Long, mTicks As Long

Private Sub UserControl_Initialize()
    gDials = gDials + 1
    Text1.Text = gName & gDials
End Sub

Private Sub UserControl_Terminate()
    gDials = gDials - 1
End Sub

Private Sub UserControl_Paint()
    Cls
    Print "value"; mValue; " of"; gTurns
    Line (0, 300)-(mValue * 20, 420), vbRed, BF
End Sub

Private Sub Timer1_Timer()
    mTicks = mTicks + 1
End Sub

Public Sub Turn(ByVal By As Long)
    mValue = mValue + By: gTurns = gTurns + 1
    Timer1.Enabled = True
    Refresh
    RaiseEvent Turned(By, App.ThreadID)
End Sub

' How many dials and Mains this thread has, how often one was turned, the text, on the thread Thread; and whether its timer runs.
Public Function Says() As String
    Says = gDials & "/" & gMains & "/" & gTurns & "/" & Text1.Text & "/" & (mTicks > 2)
End Function

Public Property Get Thread() As Long
    Thread = App.ThreadID
End Property
