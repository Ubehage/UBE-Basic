Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public FailInit As Boolean

Private Sub Report(ByVal Label As String)
  Console.WriteLine Label & " err " & Err.Number
  Err.Clear
End Sub

Private Sub LeaveLoop()
  Dim I As Long
  For I = 1 To 2
    With New Kid
      .Run
      If (I = 1) Then Exit For
    End With
  Next I
  Console.WriteLine "after exit for " & I
End Sub

Private Sub LeaveByGoTo()
  With New Kid
    .Run
    GoTo Done
  End With
Done:
  Console.WriteLine "after goto out"
End Sub

Private Sub Again()
  Dim I As Long
  For I = 1 To 3
    With New Kid
      .Run
    End With
  Next I
  Console.WriteLine "again end"
End Sub

Private Sub ErrorInWith()
  On Error Resume Next
  FailInit = True
  With New Kid
    Console.WriteLine "in failed with"
    .Run
    Report "failed with run"
  End With
  Report "failed with end"
End Sub

Sub Main()
  Console.Show
  On Error Resume Next
  LeaveLoop
  LeaveByGoTo
  Again
  ErrorInWith
  Console.WriteLine "end of main"
End Sub
