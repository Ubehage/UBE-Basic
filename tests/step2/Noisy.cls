VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Noisy"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Its Class_Terminate has an error of its own; the caller's Err must not see it.

Private Sub Class_Initialize()
    Console.WriteLine "noisy made"
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Error 5
    Console.WriteLine "noisy terminate sees " & Err.Number
End Sub
