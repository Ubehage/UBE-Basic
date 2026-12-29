VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Counter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' A counter with a title, a link to another counter, and messages when it ends.

Public Title As String
Private mCount As Long
Private mNext As Counter

Public Sub Add(ByVal N As Long)
    mCount = mCount + N
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Let Count(ByVal Value As Long)
    If Value < 0 Then Err.Raise 5
    mCount = Value
End Property

Public Property Get NextOne() As Counter
    Set NextOne = mNext
End Property

Public Property Set NextOne(ByVal Value As Counter)
    Set mNext = Value
End Property

Public Function Twice() As Counter
    Dim c As Counter
    Set c = New Counter
    c.Title = Title & "x2"
    c.Count = mCount * 2
    Set Twice = c
End Function

Public Function Self() As Counter
    Set Self = Me
End Function

Friend Sub Reset()
    mCount = 0
End Sub

Private Sub Class_Initialize()
    Title = "unnamed"
End Sub

Private Sub Class_Terminate()
    Console.WriteLine "Counter " & Title & " terminated (count " & mCount & ")"
End Sub
