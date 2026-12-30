Attribute VB_Name = "Bump"
Option Explicit
Private mN As Long

Public Function Bumped() As Long
    mN = mN + 1
    Bumped = mN
End Function
