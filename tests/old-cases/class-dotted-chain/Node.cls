VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Node"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Public NextOne As Node
Private mValue As Long

Private Sub Class_Terminate()
  Console.WriteLine "  term " & Name
End Sub

Public Property Get Value() As Long
  Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
  Console.WriteLine "  let " & Name & " " & NewValue
  mValue = NewValue
End Property

Public Property Get Kid() As Node
  Console.WriteLine "  kid of " & Name
  Set Kid = NextOne
End Property

Public Property Set Kid(ByVal Item As Node)
  Set NextOne = Item
End Property

Public Function Twice(ByVal N As Long) As Long
  Twice = N * 2
  Console.WriteLine "  twice in " & Name
End Function

Public Sub Show()
  Console.WriteLine "  show " & Name
End Sub

Public Sub Inside()
  Console.WriteLine "  inside " & Me.NextOne.Name & " " & NextOne.Name & " " & Kid.Name
  Me.NextOne.Name = Me.NextOne.Name & "!"
  Kid.Value = 4
End Sub
