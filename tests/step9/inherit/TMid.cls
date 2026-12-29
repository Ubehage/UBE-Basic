VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "TMid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Inherits TBase
Private mExtra As String
Private mList As Collection
Public Event Extra(ByVal n As Long)

Private Sub Class_Initialize()
    Add "mid-init"
    Set mList = New Collection
    mExtra = "x" & Tag
End Sub

Friend Function Kind() As String
    Kind = "mid"
End Function

Public Sub Poke(ByVal n As Long)
    RaiseEvent Extra(n)
    RaiseEvent Done
    mList.Add n
    Size = Size + n
End Sub

Public Property Get Count() As Long
    Count = CLng(mList.Count)
End Property
