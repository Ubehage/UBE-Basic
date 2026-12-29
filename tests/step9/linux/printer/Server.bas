Attribute VB_Name = "Server"
Option Console
' What a program sees when the print server cannot be reached or answers badly.
Sub Main()
    Dim t As Single
    Console.Show
    t = Timer
    On Error Resume Next
    Console.WriteLine "printers " & Printers.Count & ", " & Printer.DeviceName
    If Err Then Console.WriteLine "  error " & Err.Number & " " & Err.Description: Err.Clear
    Set Printer = Printers(Printers.Count - 1)
    If Err Then Console.WriteLine "  error " & Err.Number & " " & Err.Description: Err.Clear
    Printer.Print "Text"
    If Err Then Console.WriteLine "  Print: error " & Err.Number & " " & Err.Description: Err.Clear
    Printer.EndDoc
    If Err Then Console.WriteLine "  EndDoc: error " & Err.Number & " " & Err.Description: Err.Clear
    Console.WriteLine "end after " & Format$(Timer - t, "0.0") & " s"
End Sub
