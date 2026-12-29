VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Node"
'A link of a chain: it holds the next one, and its Class_Terminate counts.
Option Explicit
Public NextNode As Node

Private Sub Class_Terminate()
  Count = Count + 1
End Sub
