VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function Peek4(ByVal P As LongPtr) As Long
  Peek4 = PeekLong(P)
End Function

Public Function Units(ByVal P As LongPtr) As Long
  Do While (PeekInteger(P + (Units * 2)) <> 0)
    Units = Units + 1
  Loop
End Function
