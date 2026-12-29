VERSION 5.00
Begin VB.Form F2 
   Caption         =   "Owner form"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7500
   LinkTopic       =   "F2"
   ScaleHeight     =   3600
   ScaleWidth      =   7500
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Go 
      Caption         =   "&Go"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox Box 
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   3000
   End
   Begin VB.Timer Tick 
      Interval        =   100
      Left            =   1800
      Top             =   240
   End
End
Attribute VB_Name = "F2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mCount As Long, mGone As Boolean
Private Sub Form_Load()
    Move 0, 0
End Sub
Private Sub Tick_Timer()
    mCount = mCount + 1
    Line (mCount * 60, 2400)-Step(40, 600), vbRed, BF

End Sub
Private Sub Go_Click()
    Say "Go was clicked": If Not mGone Then mGone = True: Start
End Sub
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Say "form key " & KeyCode
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Say "queryunload " & UnloadMode
End Sub
Private Sub Start()
    Dim i As Long
    Select Case Command$
    Case "box": Say "box " & MsgBox("Over the form", vbYesNo + vbQuestion) & " ticks " & mCount
    Case "input": Say "input " & InputBox("Over the form", "Input", "abc") & " ticks " & mCount
    Case "two"
        CallNew Threaded(1)
        CallNew Threaded(2)
        Say "box " & MsgBox("From the form's thread", vbOKCancel, "Main") & " ticks " & mCount
    Case "threads"
        CallNew Threaded(1)
    Case "error": i = 5: i = i \ (i - 5)
    Case "terr": CallNew Fails(0)
    Case "keys": Box.SetFocus: SendKeys "Hello, W{BS}World +(ab)c {(}%{)} æøå €日 {LEFT 3}|{TAB}", True: Say "text [" & Box.Text & "] focus " & ActiveControl.Name
    Case "keys2": Box.SetFocus: SendKeys "abc{BADKEY}d", True
    End Select
End Sub
