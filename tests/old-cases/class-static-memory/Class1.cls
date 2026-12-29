VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Sub Class_Initialize()
  Made = (Made + 1)
End Sub

Private Sub Class_Terminate()
  Ended = (Ended + 1)
End Sub

Public Sub Keep(ByVal Text As String)
  Static Kept As String
  Kept = Text
End Sub

Public Sub Hold(ByVal Text As String)
  Static Self As Class1
  Static Kept As String
  Static Again As Variant
  Kept = Text
  Set Self = Me
  Set Again = Me
End Sub
