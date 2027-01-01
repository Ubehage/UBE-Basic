VERSION 5.00
Begin VB.Form FAlone 
   Caption         =   "Alone"
   ClientHeight    =   1200
   ClientLeft      =   300
   ClientTop       =   900
   ClientWidth     =   3300
   StartUpPosition =   0  'Manual
   Begin VB.Timer tmrTick 
      Interval        =   50
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "FAlone"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' One form and one thread: "taskkill /PID" without /F asks the program to end. The form says no, and everything works as before; the second time it says yes.
Option Explicit
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private mTicks As Long, mAsked As Long, mBad As Long

Private Sub Form_Load()
    Open "Alone.txt" For Append As #1
End Sub

Private Sub tmrTick_Timer()
    mTicks = mTicks + 1
    If mTicks = 10 Or mTicks = 60 Then Shell "taskkill /PID " & GetCurrentProcessId(), vbHide
    If mTicks < 200 Then Exit Sub
    Print #1, "HANGS, asked " & mAsked & " times, wrong " & mBad + 1
    End
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    mAsked = mAsked + 1
    Print #1, "asked at tick " & mTicks & ", mode " & UnloadMode
    If UnloadMode <> vbAppTaskManager Then mBad = mBad + 1
    If mTicks < 60 Then Cancel = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If mAsked <> 2 Or mTicks < 60 Then mBad = mBad + 1
    Print #1, "unloaded, good " & 3 - mBad & ", wrong " & mBad
End Sub
