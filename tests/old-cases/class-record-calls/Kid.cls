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

Private Sub Class_Terminate()
  Console.WriteLine "end " & Name
End Sub

Public Sub Run()
  Console.WriteLine "run " & Name
End Sub

Public Function Twice(ByVal N As Long) As Long
  Console.WriteLine "twice " & Name
  Twice = (N * 2)
End Function

Public Sub Drop()
  Set R(1).First = Nothing
  Console.WriteLine "dropped, still " & Name
End Sub
