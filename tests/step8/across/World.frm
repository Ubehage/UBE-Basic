VERSION 5.00
Begin VB.Form World
   Caption = "One object, several threads"
   ClientHeight = 1200
   ClientLeft = 600
   ClientTop = 600
   ClientWidth = 4500
   StartUpPosition = 2
   Begin VB.Timer Timer1
      Interval = 200
      Left = 120
      Top = 120
   End
End
Attribute VB_Name = "World"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Form 1 begins; form 2 is of another thread, which has the object made.
Private Sub Timer1_Timer()
    Dim t As Thread, n As Long
    Timer1.Enabled = False
    If Tag = "2" Then MakeHere: Exit Sub
    Console.Show
    AcrossAll
    Set t = CallNew SecondForm()
    Do Until IsMade(): DoEvents: Loop
    UseMade "made by the thread of another form", 300
    Set t = CallNew UseMade("the same, a third thread", 300)
    Do While t.Running: DoEvents: Loop
    t.Wait
    LetGo
    Totals
    CloseAll
End Sub
