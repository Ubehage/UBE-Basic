Attribute VB_Name = "ResNone"
' A program without resources: error 326 each time.
Option Explicit

Sub Main()
    Console.Show
    Dim v As Variant, p As StdPicture
    On Error Resume Next
    v = LoadResString(101)
    Console.WriteLine Err.Number & " " & Err.Description: Err.Clear
    v = LoadResData("ABC", "XYZ")
    Console.WriteLine Err.Number & " " & Err.Description: Err.Clear
    v = LoadResData(1, 6)
    Console.WriteLine Err.Number & " " & Err.Description: Err.Clear
    Set p = LoadResPicture(1, vbResIcon)
    Console.WriteLine Err.Number & " " & Err.Description
End Sub
