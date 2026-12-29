VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Collection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class with the name of a class of the library.
Option Explicit
Private mSum As Long

Public Sub Add(ByVal Value As Long)
    mSum = mSum + Value
End Sub

Public Property Get Count() As String
    Count = "sum " & mSum
End Property
