VERSION 5.00
Begin VB.Form Listener
   Caption         =   "Listener"
   ClientHeight    =   1400
   ClientLeft      =   600
   ClientTop       =   600
   ClientWidth     =   3600
   StartUpPosition =   0
   Begin VB.Label Label1
      Caption         =   "-"
      Height          =   300
      Left            =   120
      Top             =   120
      Width           =   2400
   End
   Begin Hear.Ring Ring1
      Height          =   500
      Left            =   120
      Top             =   600
      Width           =   2500
   End
   Begin VB.Timer Timer1
      Enabled         =   0   'False
      Interval        =   50
      Left            =   3000
      Top             =   120
   End
End
Attribute VB_Name = "Listener"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public WithEvents O As UbeHear.Caller
Attribute O.VB_VarHelpID = -1
Public Heard As Long, Elsewhere As Long, Does As String, Home As Long, InEvent As Long

Private Sub Form_Load()
    Home = App.ThreadID
End Sub

Private Sub O_Asks(ByVal N As Long, Answer As Long)
    Dim f As Listener
    If App.ThreadID <> Home Then Elsewhere = Elsewhere + 1
    Select Case Does
    Case "nested": Answer = O.Add(0) + N
    Case "modal"
        Set f = New Listener
        f.Caption = "modal " & N: f.Timer1.Enabled = True
        InEvent = 1
        f.Show vbModal
        InEvent = 0
        Answer = N
    Case "box"
        InEvent = 1
        If MsgBox("in the event", vbOKOnly, Caption) = vbOK Then Answer = N
        InEvent = 0
    Case Else: Answer = N
    End Select
    Heard = Heard + 1
    Label1.Caption = N
End Sub

Public Function Told(ByVal N As Long) As Long
    Heard = Heard + 1
    Label1.Caption = N
    Told = N
End Function

' Closes the modal one.
Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Unload Me
End Sub
