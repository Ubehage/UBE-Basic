VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Leaf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Counter without messages (Counter's Class_Terminate prints), for the leak test.

Public Title As String
Private mCount As Long
Private mNext As Leaf

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Let Count(ByVal Value As Long)
    mCount = Value
End Property

Public Property Get NextOne() As Leaf
    Set NextOne = mNext
End Property

Public Property Set NextOne(ByVal Value As Leaf)
    Set mNext = Value
End Property

Public Function Twice() As Leaf
    Set Twice = New Leaf
    Twice.Title = Title & "x2"
    Twice.Count = mCount * 2
End Function

Private Sub Class_Terminate()
    mCount = -1
End Sub
