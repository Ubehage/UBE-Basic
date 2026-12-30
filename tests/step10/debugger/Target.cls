VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Target"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mHits As Long

Public Sub Hit()
    AtomicAdd mHits, 1
End Sub

Public Function Hits() As Long
    Hits = mHits
End Function
