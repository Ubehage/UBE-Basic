VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Clerk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mSum As Long

Public Function Add(ByVal Number As Long) As Long
    mSum = mSum + Number
    Add = mSum
End Function

Public Property Get Sum() As Long
    Sum = mSum
End Property
