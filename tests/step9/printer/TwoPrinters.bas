Attribute VB_Name = "TwoPrinters"
Option Explicit

' Several printers in use at once. Only in the virtual machine, with the printers "UBE test" and "UBE second", whose ports are
' files in the program's folder.
Private Function Named(ByVal Which As String) As Printer
    Dim p As Printer
    For Each p In Printers
        If p.DeviceName = Which Then Set Named = p
    Next
End Function

Private Sub Say(ByVal What As String, ByVal P As Printer)
    Print #1, What; ": "; P.DeviceName; " page"; P.Page; " paper"; P.PaperSize; " orientation"; P.Orientation; " track "; P.TrackDefault
End Sub

Sub Main()
    Dim a As Printer, b As Printer
    On Error GoTo Failed
    Open "results.txt" For Output As #1
    Print #1, "count"; Printers.Count
    Say "default", Printer
    Set a = Named("UBE test")
    Set b = Named("UBE second")
    b.Orientation = vbPRORLandscape
    a.Print "First printer, page 1"
    b.Print "Second printer, landscape"
    a.NewPage
    a.Print "First printer, page 2"
    Say "a", a
    Say "b", b
    a.EndDoc
    b.EndDoc
    Say "a", a
    Set Printer = b
    Say "Printer", Printer
    Print #1, "Printer Is b: "; Printer Is b
    Set Printer = a
    Say "Printer", Printer
    Set Printer = Nothing
    Say "Printer", Printer
    Print #1, "done"
    Exit Sub
Failed:
    Print #1, "error"; Err.Number; Err.Description
End Sub
