VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

'Class_Terminate changes Err in five ways (Mode); Mode 5 replaces the description quietly.
Public Mode As Long

Private Sub Class_Terminate()
  If (Mode = 1) Then Err.Raise 1000, , "inside"
  If (Mode = 2) Then Err.Raise 5, , "inside five"
  If (Mode = 3) Then Err.Description = "changed"
  If (Mode = 4) Then Err.Clear
  If (Mode = 5) Then
    Err.Description = String$(1000, "y")
    Exit Sub
  End If
  Console.WriteLine "  in terminate: " & Err.Number & " " & Err.Description
End Sub
