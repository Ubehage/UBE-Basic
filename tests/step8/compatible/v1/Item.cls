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

' The first one: what programs are compiled for.
Public Enum Kinds
    kindSmall = 1
    kindLarge = 2
End Enum
Public Type Spot
    X As Long
    Y As Long
End Type
Public Event Changed(ByVal Size As Long)
Public Name As String
Private mSize As Long

Public Function Version() As String
    Version = "v1"
End Function

Public Property Get Size() As Long
    Size = mSize
End Property
Public Property Let Size(ByVal V As Long)
    mSize = V
    RaiseEvent Changed(V)
End Property

Public Function Twice(ByVal N As Long) As Long
    Twice = 2 * N
End Function

Public Function Place(ByVal Kind As Kinds) As Spot
    Place.X = Kind: Place.Y = mSize
End Function
