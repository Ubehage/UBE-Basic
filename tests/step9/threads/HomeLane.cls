VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "HomeLane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Public N As Long
' Threads meet here: a form of each, a font, and how many are ready.
Public A As Object
Public B As Object
Public Letters As Object

Public Sub Ready()
    Dim k As Long
    k = AtomicAdd(N, 1)
End Sub
