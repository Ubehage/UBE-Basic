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

Public Other As Class1
Public Name As String

Private Sub Class_Initialize()
  Made = Made + 1
  Name = "o" & Made
  Console.WriteLine "init " & Name
  If FailInit Then Err.Raise 5
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "term " & Name
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = N * 2
End Function

Public Function Self() As Class1
  Set Self = Me
End Function
