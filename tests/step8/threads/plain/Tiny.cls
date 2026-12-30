VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Tiny"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Function Counted() As Long
    Static n As Long
    n = n + 1
    Counted = n
End Function

Public Function Bump() As Long
    Bump = Bumped()
End Function
