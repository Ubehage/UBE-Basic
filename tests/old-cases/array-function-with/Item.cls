VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Item"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String

Public Sub Run()
  Console.WriteLine "run " & Name
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = N * 2
End Function

Private Sub Class_Terminate()
  Console.WriteLine "end " & Name
End Sub
