Attribute VB_Name = "StopParse"
Option Explicit
' Step 4.11: Stop takes nothing after it (compiler/DESIGN.md "Stop").

Sub Main()
    Stop 1
    Stop: Stop
    Stop()
End Sub
