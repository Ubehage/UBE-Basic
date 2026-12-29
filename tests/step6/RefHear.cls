VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "RefHear"
Option Explicit
Public WithEvents Box As RefBox
Attribute Box.VB_VarHelpID = -1
Public Heard As String

Private Sub Box_Told(ByVal V As Variant, W As Variant, X() As Variant)
    Heard = Heard & TypeName(V) & V & "," & W & "," & X(1) & ";"
    V = "mine": W = W + 1: X(1) = X(1) & "y"
End Sub
