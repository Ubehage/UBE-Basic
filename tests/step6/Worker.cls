VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Worker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements Speaker

Public Tag As String
Public Counted As Long

Private Function Speaker_Speak() As String
    Speaker_Speak = Tag & " speaks"
End Function

Public Function Times(ByVal N As Long) As String
    Dim k As Long
    For k = 1 To N: Times = Times & Tag: Next
End Function

Public Function AddUp(ParamArray P() As Variant) As Variant
    Dim x As Variant
    For Each x In P: AddUp = AddUp + x: Next
End Function

Friend Function Hidden(ByVal N As Long) As String
    Hidden = "hidden " & N
End Function

Public Property Get Self() As Worker
    Set Self = Me
End Property

Private Function Mine() As String
    Mine = "private " & Tag
End Function

Public Function OwnThread() As String
    Dim t As Thread
    Set t = CallNew Mine
    t.Wait
    OwnThread = t.Result
End Function

Public Sub Rename(ByVal NewTag As String)
    Tag = NewTag
End Sub

Public Sub Count(ByVal N As Long)
    Dim k As Long
    For k = 1 To N: AtomicAdd Counted, 1: Next
End Sub

Private Sub Class_Terminate()
    AtomicAdd Ended, 1
End Sub
