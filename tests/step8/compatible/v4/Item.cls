VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Item"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Twice takes something else: programs that were compiled for the others cannot use it.
Public Enum Kinds
    kindSmall = 1
    kindLarge = 2
    kindHuge = 3
End Enum
Public Type Spot
    X As Long
    Y As Long
End Type
Public Event Emptied()
Public Event Changed(ByVal Size As Long)
Private mSize As Long
Private mName As String

Public Property Get Area() As Double
    Area = CDbl(mSize) * mSize
End Property

Public Function Thrice(ByVal N As Long) As Long
    Thrice = 3 * N
End Function

Public Function Place(ByVal Kind As Kinds) As Spot
    Place.X = Kind: Place.Y = mSize
End Function

Public Function Twice(ByVal N As Double) As Double
    Twice = 2 * N
End Function

Public Property Let Size(ByVal V As Long)
    mSize = V
    If V = 0 Then RaiseEvent Emptied
    RaiseEvent Changed(V)
End Property
Public Property Get Size() As Long
    Size = mSize
End Property

Public Property Get Name() As String
    Name = mName
End Property
Public Property Let Name(ByVal V As String)
    mName = V
End Property

Public Function Version() As String
    Version = "v4"
End Function
