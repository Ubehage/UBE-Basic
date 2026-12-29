Attribute VB_Name = "GF"
Option Explicit
Option Console
Sub Main()
    Dim f As Variant
    Console.Show
    Clipboard.Clear
    Clipboard.SetData LoadPicture("rgb24.bmp")
    For Each f In Array(9, 0, 3, 99)
        Err.Clear
        Console.WriteLine f & ": " & Clipboard.GetFormat(f) & " error " & Err.Number & " " & Err.Description
    Next
End Sub
