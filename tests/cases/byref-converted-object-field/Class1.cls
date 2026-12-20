VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Option Explicit

Public VFld As Variant
Public SFld As String
Public LFld As Long

'Inside the class a field by its plain name is a variable: a Long passed itself is written by the callee.
Public Sub Inside()
  Inc LFld
  Console.WriteLine "inside LFld " & CStr(LFld)
End Sub
