VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Node"
'A node of a chain: each holds the next.
Option Explicit
Public NextNode As Node

Private Sub Class_Terminate()
  Ended = Ended + 1
End Sub
