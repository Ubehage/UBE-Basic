Attribute VB_Name = "Errors"
Option Console
' What goes wrong while printing.
Private Declare Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Private Declare Function system Lib "libc.so.6" (ByVal s As String) As Long

Private Sub Sh(ByVal Text As String)
    Console.WriteLine "   $ " & Text
    system Text
End Sub

Private Sub Say(ByVal What As String)
    Console.WriteLine What & " -> " & IIf(Err.Number = 0, "fine", "error " & Err.Number & " (" & Err.Description & ")")
    Err.Clear
End Sub

Private Function Named(ByVal Which As String) As Printer
    Dim p As Printer
    For Each p In Printers
        If p.DeviceName = Which Then Set Named = p
    Next
End Function

Sub Main()
    Dim p As Printer, n As String, t As Single
    Console.Show
    n = "ube_bad"
    On Error Resume Next
    Sh "lpadmin -p " & n & " -E -v socket://localhost:9101 -m raw"
    Set p = Named(n)
    Sh "cupsdisable " & n
    p.Print "paused": Say "paused, Print": p.EndDoc: Say "paused, EndDoc"
    Sh "lpstat -o " & n & " | wc -l": Sh "cancel -a " & n & "; cupsenable " & n
    Sh "cupsreject " & n
    p.Print "rejected": Say "rejecting, Print": p.EndDoc: Say "rejecting, EndDoc"
    Sh "cupsaccept " & n
    p.Print "begun": Say "accepting, Print"
    Sh "cupsreject " & n
    p.EndDoc: Say "rejecting now, EndDoc": Sh "cupsaccept " & n
    p.Print "again": Say "accepting again, Print": p.EndDoc: Say "EndDoc"
    p.Print "one": Say "Print"
    Sh "sleep 1; lpadmin -x " & n
    p.NewPage: Say "removed, NewPage": p.Print "two": Say "removed, Print": p.EndDoc: Say "removed, EndDoc"
    p.Print "three": Say "removed, Print": p.EndDoc: Say "removed, EndDoc"
    Console.WriteLine "in Printers: " & (Not Named(n) Is Nothing)
    p.PaperSize = 9: Say "removed, PaperSize"
    p.PaperSize = 299: Say "PaperSize 299"
    Set p = Named("ube_pdf")
    p.PaperSize = 8: Say "PaperSize 8 (A3) it does not have"
    Console.WriteLine "   paper " & p.PaperSize
    p.Print "kill": p.KillDoc: Say "KillDoc": p.EndDoc: Say "EndDoc after it"
End Sub
