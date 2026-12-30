VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Crate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Hands Items over: it stays as it was, but breaks when Item does.
Private mItem As Item

Public Sub Take(ByVal It As Item)
    Set mItem = It
End Sub

Public Function Fetch() As Item
    If mItem Is Nothing Then Set mItem = New Item: mItem.Name = "made here"
    Set Fetch = mItem
End Function
