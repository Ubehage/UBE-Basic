VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ChangeMe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mAsked As Long

Public Function Worth(ByVal N As Long) As Double
    mAsked = mAsked + 1
    Worth = Half(N)
End Function

Private Function Half(ByVal N As Long) As Double
    Half = N / 2
End Function

Public Property Get Size() As Long
    Size = mAsked
End Property
