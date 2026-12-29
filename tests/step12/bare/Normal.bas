Attribute VB_Name = "Normal"
' The checks that need no memory at an address, in an ordinary program (README.md).
Option Explicit

Private mFailed As Long

Public Function Main() As Long
    Console.Show
    RunChecks
    Console.WriteLine "Failed: " & mFailed
    Main = mFailed
End Function

Public Sub Report(ByVal Number As Long, ByVal Good As Boolean)
    If Not Good Then mFailed = mFailed + 1
    Console.WriteLine Number & IIf(Good, " ok", " WRONG")
End Sub
