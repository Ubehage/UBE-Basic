VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class whose Property Let and Set have Optional parameters before the value, called from Program.bas early
' and late (As Object).
Option Explicit
Public Info As String
Private Vs(1 To 2) As Long

Property Set R(Optional K As Long = 1, ByVal NewR As Object)
  Info = "Set " & K & " " & (NewR Is Nothing)
End Property

Property Let R(Optional K As Long = 1, ByVal NewR As Variant)
  Info = "Let " & K & " " & NewR
End Property

Property Get V(Optional K As Long = 2) As Long
  V = Vs(K)
End Property

Property Let V(Optional K As Long = 2, ByVal NewV As Long)
  Vs(K) = NewV
End Property
