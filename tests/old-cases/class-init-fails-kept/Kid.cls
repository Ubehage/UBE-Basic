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

Public Name As String
Public Other As Kid

Private Sub Class_Initialize()
  Made = (Made + 1)
  Name = "k" & CStr(Made)
  Console.WriteLine "init " & Name
  If Not Failing Then Exit Sub
  If (Made = 2) Then Set Keep = Me
  If (Made = 3) Then Set Kept(1) = Me
  If (Made = 4) Then Set Holder.Other = Me
  If (Made = 5) Then Set Me.Other = Me
  Err.Raise 5
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "term " & Name
End Sub
