VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Holder"
Option Explicit

Public Inner As New Kid

Private Sub Class_Terminate()
  On Error Resume Next
  Console.WriteLine "  end holder"
End Sub
