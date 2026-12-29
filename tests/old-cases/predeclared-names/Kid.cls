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

Private Sub Class_Terminate()
  Console.WriteLine "  term " & Name
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = (N * 2)
End Function
