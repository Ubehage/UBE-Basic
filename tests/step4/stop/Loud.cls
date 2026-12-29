VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Loud"
Option Explicit
' Step 4.11: Stop ends the program as End: no Class_Terminate runs (StopMain.bas, StopThread.bas).

Private Sub Class_Terminate()
    Console.WriteLine "terminate ran"
End Sub
