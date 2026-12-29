VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Worker"
'A method that fails half-way with no handler (Err.Raise and division by zero), and one it calls.
Option Explicit
Public Steps As Long

Public Function Work(ByVal N As Long) As Long
  Work = 7
  Work = Inner(N)
  Steps = (Steps + 1)
  Work = 8
End Function

Private Function Inner(ByVal N As Long) As Long
  If (N = 1) Then Err.Raise 1234, , "Inner failed"
  Inner = (1 \ N)
  Steps = (Steps + 10)
End Function
