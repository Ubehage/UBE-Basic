VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 1  'vbSimpleBound
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Card"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' A class whose properties can show the fields of a record.
Option Explicit
Private mName As String
Private mPoints As Long
Public Watcher As Object

Public Property Get Name() As String
Attribute Name.VB_MemberFlags = "34"
    Name = mName
End Property

Public Property Let Name(ByVal NewName As String)
    If Not CanPropertyChange("Name") Then Exit Property
    mName = NewName
    PropertyChanged "Name"
End Property

Public Property Get Points() As Long
Attribute Points.VB_MemberFlags = "4"
    Points = mPoints
End Property

Public Property Let Points(ByVal NewPoints As Long)
    mPoints = NewPoints
    PropertyChanged "Points"
End Property

Private Sub Class_Terminate()
    If Not Watcher Is Nothing Then Watcher.Note "Card is gone"
End Sub
