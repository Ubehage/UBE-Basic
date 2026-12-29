Attribute VB_Name = "FarUseMain"
' A program that starts an ActiveX EXE (Windows only).
Option Explicit

Sub Main()
    Dim c As Clerk, n As Long
    Set c = New Clerk
    n = c.Add(5)
    n = c.Add(6)
    Debug.Print "sum"; c.Sum; n
End Sub
