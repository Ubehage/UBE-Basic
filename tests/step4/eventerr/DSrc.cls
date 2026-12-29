VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DSrc"
Option Explicit
' Event errors found when the declarations are worked out.

Private Type Pt
    X As Long
End Type

Public Event Twice()
Public Event Twice(ByVal N As Long)
Public Event Moves(P As Pt)
Public Event Moves2(Ps() As Pt)
