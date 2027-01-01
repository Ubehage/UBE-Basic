VERSION 5.00
Begin VB.UserControl Bar
   ClientWidth = 3000
   ClientHeight = 300
   BorderStyle = 1
   AutoRedraw = -1
   Begin VB.TextBox txtB
      Left = 0
      Top = 0
      Width = 900
      Height = 300
      TabIndex = 0
      Text = ""
   End
   Begin VB.Timer tmrB
      Left = 0
      Top = 0
      Interval = 50
   End
End
Attribute VB_Name = "Bar"
Option Explicit
Private mV As Long, mTicks As Long
Public Event Changed(ByVal V As Long)
Public Event Tick()
Public Property Get Value() As Long
    Value = mV
End Property
Public Property Let Value(ByVal V As Long)
    If V < 0 Or V > 1000 Then Err.Raise 380
    mV = V
    txtB.Text = V
    Line (900, 0)-(900 + V * 2, 300), vbRed, BF
    RaiseEvent Changed(V)
End Property
Public Property Get Shown() As String
    Shown = txtB.Text
End Property
Private Sub tmrB_Timer()
    RaiseEvent Tick
End Sub
Private Sub txtB_Change()
    AtomicAdd TextChanges, 1
    Check App.ThreadID = MainID, "event of a control inside the control: on the forms' thread"
End Sub
