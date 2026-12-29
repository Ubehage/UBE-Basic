VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Kid"
Option Explicit

Public Name As String
Public Partner As Kid

Private Sub Class_Initialize()
  Made = (Made + 1)
  Name = "k" & Made
  Console.WriteLine "  init " & Name
  If FailInit Then
    FailInit = False
    Err.Raise 5
  End If
End Sub

Private Sub Class_Terminate()
  Console.WriteLine "  end " & Name
End Sub

Public Function Twice(ByVal N As Long) As Long
  Twice = (N * 2)
End Function

Public Function IsKid() As Boolean
  IsKid = TypeOf Me Is Kid
End Function

Public Sub Run()
  Console.WriteLine "  run " & Name
End Sub
