VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 1  'Persistable
END
Attribute VB_Name = "Pet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A Persistable class of the program that uses the component; it keeps an object of that.
Option Explicit
Public Owner As Object
Public Log As String

Private Sub Class_Initialize()
    Log = "I"
End Sub
Private Sub Class_InitProperties()
    Log = Log & "N"
End Sub
Private Sub Class_ReadProperties(PropBag As PropertyBag)
    Log = Log & "R"
    Set Owner = PropBag.ReadProperty("Owner", Nothing)
End Sub
Private Sub Class_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Owner", Owner, Nothing
End Sub
