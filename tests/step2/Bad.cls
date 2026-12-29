VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Bad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Class_Terminate with an error nobody handles: the program reports it and ends (as an event in VB6).

Private Sub Class_Terminate()
    Dim d As Long
    Console.WriteLine "bad terminate runs"
    d = 1 \ d
    Console.WriteLine "not reached"
End Sub
