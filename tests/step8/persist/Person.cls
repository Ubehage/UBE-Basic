VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 1  'Persistable
END
Attribute VB_Name = "Person"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' A class whose objects can be stored: a name, an age, another person, and what happened to the object.
Public Name As String
Public Age As Long
Public Friend_ As Object
Public Log As String

Private Sub Class_Initialize()
    Log = "I"
End Sub

Private Sub Class_InitProperties()
    Log = Log & "N"
    Name = "nobody"
End Sub

Private Sub Class_ReadProperties(PropBag As PropertyBag)
    Log = Log & "R"
    Name = PropBag.ReadProperty("Name", "")
    Age = PropBag.ReadProperty("Age", 0)
    Set Friend_ = PropBag.ReadProperty("Friend", Nothing)
    On Error Resume Next
    PropBag.ReadProperty "Not there"
    If Err.Number = 327 Then Log = Log & "!"
End Sub

Private Sub Class_WriteProperties(PropBag As PropertyBag)
    Log = Log & "W"
    PropBag.WriteProperty "Name", Name, ""
    PropBag.WriteProperty "Age", Age, 0
    PropBag.WriteProperty "Friend", Friend_, Nothing
End Sub

Public Sub Rename(ByVal NewName As String)
    Name = NewName
    PropertyChanged "Name"
End Sub
