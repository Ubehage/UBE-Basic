VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Name As String

Private Sub Class_Initialize()
  Made = Made + 1
  Console.WriteLine "  init " & CStr(Made)
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "  term " & Name
End Sub

Public Sub Show()
  Console.WriteLine "  show " & Name & " " & (Me Is Kid)
End Sub
