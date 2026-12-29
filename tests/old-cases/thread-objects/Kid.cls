VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Kid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'An object of thread-objects: counts the objects made and ended, with an addition that is safe on every thread.
Option Explicit

Public Partner As Kid
Public Held As Variant
Public Name As String

Private Sub Class_Initialize()
  AtomicAdd VarPtr(Made), 1
End Sub

Private Sub Class_Terminate()
  AtomicAdd VarPtr(Ended), 1
End Sub
