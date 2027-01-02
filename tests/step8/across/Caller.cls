VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Caller"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private mTotal As Long
Event Asks(ByVal N As Long, ByRef Answer As Long)

' N times an event, whose handlers each give an answer: the sum.
Public Function Ask(ByVal N As Long) As Long
    Dim i As Long, a As Long
    For i = 1 To N
        a = 0
        RaiseEvent Asks(i, a)
        Ask = Ask + a
    Next
End Function

' The same with a call of Who.Told.
Public Function CallBack(ByVal Who As Object, ByVal N As Long) As Long
    Dim i As Long
    For i = 1 To N: CallBack = CallBack + Who.Told(i): Next
End Function

Public Function Add(ByVal N As Long) As Long
    mTotal = mTotal + N: Add = mTotal
End Function

Public Function Same(ByVal Who As Object) As Boolean
    Same = Who Is Me
End Function

Public Function Fresh() As Caller
    Set Fresh = New Caller
End Function

Public Sub Slow(ByVal Milliseconds As Long)
    Dim t As Double
    t = Timer
    Do While Timer - t < Milliseconds / 1000: Loop
End Sub
