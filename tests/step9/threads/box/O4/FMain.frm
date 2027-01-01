VERSION 5.00
Begin VB.Form FMain
   Caption = "O4 events"
   ClientWidth = 4500
   ClientHeight = 3000
   StartUpPosition = 0
   ClientLeft = 300
   ClientTop = 300
   Begin Boxed.Bar barA
      Left = 120
      Top = 120
      Width = 4000
      Height = 300
      TabIndex = 0
   End
   Begin VB.ListBox lstA
      Left = 120
      Top = 600
      Width = 4000
      Height = 1200
      TabIndex = 1
   End
End
Attribute VB_Name = "FMain"
Attribute VB_PredeclaredId = True
Option Explicit
Public Event Said(ByVal Text As String, ByRef Back As Long)
Public Total As Long, AskedOn As Long
Private mLast As String
Public Sub AddLine(ByVal Text As String)
    AtomicExchange AskedOn, App.ThreadID
    lstA.AddItem Text
    mLast = Text
End Sub
Public Property Get WhoRuns() As Long
    WhoRuns = App.ThreadID
End Property
Public Property Get Last() As String
    Last = mLast
End Property
Public Function Say(ByVal Text As String) As Long
    Dim n As Long
    n = 1
    RaiseEvent Said(Text, n)
    Say = n
End Function
Public Sub LongWork()
    Dim t As Double
    t = Timer
    Do While Timer - t < 1.5
        Total = Total + 1
    Loop
End Sub
Private Sub barA_Ask(ByVal Name As String, Answer As String, Count As Long, What As Variant)
    Check App.ThreadID = HomeID, "the UserControl's event is on the form's thread"
    Answer = "hello " & Name: Count = Count + 1: What = What & lstA.ListCount
End Sub
