VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Till"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mTotal As Long

Public Sub Take(ByVal Amount As Long)
    mTotal = mTotal + Taxed(Amount)
    Debug.Print "till"; mTotal; App.Path
End Sub

Public Property Get Total() As Long
    Total = mTotal
End Property
