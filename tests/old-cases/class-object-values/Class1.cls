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

Public Name As String
Public Other As Class1

Private Sub Class_Initialize()
  Made = Made + 1
  Name = "o" & Made
  Console.WriteLine "init " & Name
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "term " & Name
End Sub

Public Function Size() As Long
  Size = Len(Name)
End Function

Public Function Self() As Class1
  Set Self = Me
End Function

Public Function Pair() As Class1
  Set Pair = New Class1
  Set Pair.Other = Me
End Function

Public Function IsMe(ByVal X As Class1) As Boolean
  IsMe = (X Is Me)
End Function
