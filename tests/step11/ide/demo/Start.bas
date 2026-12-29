Attribute VB_Name = "Start"
Option Explicit

Public Const LIMIT As Long = 5
Public Type Point
    X As Long
    Y As Long
    Label As String
End Type
Public Enum Colour
    clRed = 1
    clGreen
End Enum

Public Sub Main()
    Dim i As Long, total As Long, p As Point, c As Counter
    Set c = New Counter
    p.X = 3: p.Y = 4: p.Label = "here"
    For i = 1 To LIMIT
        total = total + Twice(i)
        c.Add i
        Debug.Print i, total
    Next
    Debug.Print Left("total", 3), c.Value
    FMain.Show
End Sub

Public Function Twice(ByVal N As Long) As Long
    Twice = N * 2
End Function
