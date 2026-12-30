VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  DataBindingBehavior = 1  'vbSimpleBound
  DataSourceBehavior  = 0  'vbNone
END
Attribute VB_Name = "Person"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private mName As String

Public Property Get Name() As String
    Name = mName
End Property

Public Property Let Name(ByVal NewName As String)
    If Not CanPropertyChange("Name") Then Exit Property
    mName = NewName
    PropertyChanged "Name"
End Property
