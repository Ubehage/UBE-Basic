VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Life"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Tells of the program that it lives in.
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

Public Property Get Process() As Long
    Process = GetCurrentProcessId()
End Property

Public Property Get StartMode() As Long
    StartMode = App.StartMode
End Property

' The program holds an object of its own: that does not keep it running.
Public Sub HoldSelf()
    Set gKept = Me
End Sub

' A form is loaded, which does, for so long.
Public Sub KeepFor(ByVal Milliseconds As Long)
    Dim p As New Panel
    p.Caption = "The form that keeps the program running"
    p.Closer.Interval = Milliseconds
    p.Closer.Enabled = True
    p.Show
End Sub

Public Function Other() As Life
    Set Other = New Life
End Function

Public Function Numbers() As Collection
    Set Numbers = New Collection
    Numbers.Add 5
    Numbers.Add 7
End Function
