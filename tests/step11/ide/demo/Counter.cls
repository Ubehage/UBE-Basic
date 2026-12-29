VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Counter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mSum As Long
Public Event Full(ByVal Sum As Long)

Public Sub Add(ByVal Amount As Long)
    mSum = mSum + Amount
    If mSum > 100 Then RaiseEvent Full(mSum)
End Sub

Public Property Get Value() As Long
    Value = mSum
End Property
