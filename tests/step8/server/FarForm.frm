VERSION 5.00
Begin VB.Form FarForm 
   Caption         =   "The program"
   ClientHeight    =   2000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2000
   ScaleWidth      =   4000
   Begin VB.Timer Ticker 
      Interval        =   50
      Left            =   120
      Top             =   120
   End
   Begin VB.Timer Stepper 
      Interval        =   300
      Left            =   720
      Top             =   120
   End
   Begin VB.Label Note 
      Caption         =   "0"
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   900
      Width           =   3500
   End
End
Attribute VB_Name = "FarForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Forms and boxes that a program in another process shows. While this one waits in the call its timer stands still, as in VB6 (m163).
Private mParts As UbeFar.Dialogs, mStep As Long, mTicks As Long

Private Sub Ticker_Timer()
    mTicks = mTicks + 1
    Note.Caption = mTicks & " ticks, step " & mStep
End Sub

Private Sub Stepper_Timer()
    Dim t As Long, p As Long
    Stepper.Enabled = False
    mStep = mStep + 1
    t = mTicks
    Select Case mStep
    Case 1
        Me.Move 1500, 1500
        Set mParts = New UbeFar.Dialogs
        Check "AskFor", Len(mParts.AskFor("Modal, from the other program", 3000)) > 0, True
        Check "the program's timer stood still", mTicks - t, 0
    Case 2
        mParts.ShowPanel "Not modal, from the other program"
        mParts.MovePanel 450, 80
        Check "PanelText", mParts.PanelText Like "Not modal*/2" Or mParts.PanelText Like "Not modal*/1", True
    Case 3 To 8
    Case 9
        Check "the other program's timer goes on", mParts.Ticks > 10, True
    Case 10
        t = mTicks
        p = mParts.Ticks
        Check "Say", mParts.Say("From the other program. Close me!"), vbOK
        Check "the program's timer stood still with the box", mTicks - t, 0
        Check "the other program's timer went on with its box", mParts.Ticks - p >= 10, True
        mParts.ClosePanel
        Set mParts = Nothing
        Done
        Unload Me
        Exit Sub
    End Select
    Stepper.Enabled = True
End Sub
