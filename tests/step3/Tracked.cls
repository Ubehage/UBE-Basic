VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tracked"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Counts the live objects; Terminate spoils V, so a use after Terminate shows.
Public V As Long
Public Name As String
Public Child As New Tracked2
Private mShape As BShape
Private Sub Class_Initialize()
    Live = Live + 1
End Sub
Public Sub Show(ByVal n As Long)
    Console.WriteLine "show V=" & V & " n=" & n
End Sub
Public Property Set Shape(s As BShape)
    Set mShape = s
End Property
Public Property Get Shape() As BShape
    Set Shape = mShape
End Property
Public Function OwnChild() As Long
    ' Me.Child goes through the Public variable's Get, as from outside
    Me.Child.W = 11
    OwnChild = Child.W
End Function
Private Sub Class_Terminate()
    Live = Live - 1
    Console.WriteLine "term V=" & V
    V = -999
End Sub
