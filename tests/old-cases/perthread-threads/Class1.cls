VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
'An object a thread keeps in a PerThread variable (perthread-threads): it ends when the thread ends.
Option Explicit

Public Name As String

Private Sub Class_Terminate()
  Ended = Ended & Name
End Sub
