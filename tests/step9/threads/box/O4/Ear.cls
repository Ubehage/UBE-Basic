VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Ear"
Option Explicit
Private WithEvents mForm As FMain
Public Heard As Long, Where As Long
Public Sub Listen(ByVal F As FMain)
    Set mForm = F
End Sub
Private Sub mForm_Said(ByVal Text As String, Back As Long)
    Heard = Heard + 1
    Where = App.ThreadID
    If Text = "bad" Then On Error Resume Next: Err.Raise 1000
    Back = Back + Len(Text)
End Sub
