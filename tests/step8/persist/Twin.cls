VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Twin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Another class with the members of Person, which has Persistable = 1; this one has not.
Option Explicit
Implements Person

Private mName As String

Private Property Get Person_Name() As String
    Person_Name = mName
End Property
Private Property Let Person_Name(ByVal NewName As String)
    mName = NewName
End Property
Private Property Get Person_Age() As Long
    Person_Age = 7
End Property
Private Property Let Person_Age(ByVal NewAge As Long)
End Property
Private Property Get Person_Friend_() As Object
End Property
Private Property Set Person_Friend_(ByVal NewFriend As Object)
End Property
Private Property Get Person_Log() As String
End Property
Private Property Let Person_Log(ByVal NewLog As String)
End Property
Private Sub Person_Rename(ByVal NewName As String)
    mName = NewName
End Sub
