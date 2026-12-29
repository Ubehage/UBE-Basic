Attribute VB_Name = "Idle"
' A program that waits for events, for Break while no code runs.
Option Explicit

Public Shown As Long

Sub Main()
    FIdle.Show
    Shown = 1
    Load FIdle
End Sub
