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

Private Sub Class_Initialize()
  Made = Made + 1
  Name = "o" & Made
  Console.WriteLine "init " & Name
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "term " & Name
End Sub

Public Sub Run()
  Console.WriteLine "run " & Name
End Sub

Public Sub Rename(ByVal NewName As String, Optional ByVal Suffix As String = "")
  Name = NewName & Suffix
End Sub

Public Sub DropHeld()
  Set Held(1) = Nothing
  Console.WriteLine "dropped, still " & Name
End Sub

Public Sub DropPair()
  Set Kept.First = Nothing
  Console.WriteLine "dropped, still " & Name
End Sub

Public Function Size() As Long
  Size = Len(Name)
End Function
