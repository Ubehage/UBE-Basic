VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit

Private mT As Thread
Private mBad As Thread

Private Sub Class_Initialize()
    Set mT = CallNew Work()
    Set mBad = CallNew Bad()
End Sub

Private Sub Class_Terminate()
    Dim s(1 To 200) As String, k As Long
    ' strings made here would take the memory of a freed Thread record
    For k = 1 To 200
        s(k) = String$((k Mod 16) + 1, "a")
    Next
    Console.WriteLine "work: running " & mT.Running & ", has id " & (mT.ID <> 0) & ", ended " & mT.Wait(5000)
    On Error Resume Next
    mBad.Wait
    Console.WriteLine "bad: taken " & Err.Number & " " & Err.Description
    Err.Clear
    Console.WriteLine "bad again: " & mBad.Wait & " " & Err.Number
End Sub
