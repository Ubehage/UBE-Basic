VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Kid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Text As String
Public Other As Kid

Private Sub Class_Initialize()
  Text = String$(200, "x")
  If (Mode = 0) Then Exit Sub
  If (Mode = 1) Then Set Keep = Me
  If (Mode = 2) Then Set Keeps(Slot) = Me
  If (Mode = 3) Then Set Me.Other = Me
  Err.Raise 5
End Sub

Private Sub Class_Terminate()
  Ended = (Ended + 1)
End Sub
