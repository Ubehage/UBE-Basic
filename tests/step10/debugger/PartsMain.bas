Attribute VB_Name = "PartsMain"
' A program with a DLL of its own and a form.
Option Explicit

Sub Main()
    Dim a As Adder, h As Hearing
    Set a = New Adder
    Set h = New Hearing
    Set h.Source = a
    a.Add 5
    a.Add 6
    Debug.Print "sum"; a.Sum; h.Heard
    FDebug.Show
End Sub
