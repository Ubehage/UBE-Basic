VERSION 5.00
Begin VB.Form Robot 
   Caption         =   "Robot"
   ClientHeight    =   1200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   ScaleHeight     =   1200
   ScaleWidth      =   2400
   Begin VB.Timer tmrNext 
      Interval        =   100
      Left            =   120
      Top             =   120
   End
End
Attribute VB_Name = "Robot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Drags with the mouse while the program waits: a scroll bar that is held keeps the program until it is let go.
Option Explicit
Private mX As Long
Private mTo As Long
Private mY As Long
Private mStep As Long
Public Held As String             ' how it was just before it was let go

Public Sub Drag(ByVal X As Long, ByVal ToX As Long, ByVal Y As Long)
    mX = X: mTo = ToX: mY = Y: mStep = 0
End Sub

Private Sub tmrNext_Timer()
    mStep = mStep + 1
    If mStep = 1 Then Go mX, mY: Exit Sub
    If mStep = 2 Then Button True: Exit Sub
    If mX < mTo Then mX = mX + 10: Go mX, mY: Exit Sub
    If mStep < 12 Then Exit Sub
    If mStep = 12 Then Held = FirstDoc.Scrolls & " " & FirstDoc.ViewportLeft: Exit Sub
    tmrNext.Enabled = False
    Button False
    mStep = 0
End Sub

Public Property Get IsDone() As Boolean
    IsDone = Not tmrNext.Enabled
End Property
