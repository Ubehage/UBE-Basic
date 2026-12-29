Attribute VB_Name = "Papers"
Option Console
' Every paper a printer has: its number, size and what can be printed on.
Sub Main()
    Dim p As Printer, i As Long
    Console.Show
    For Each p In Printers
        If p.DeviceName = Command$ Then
            For i = 1 To 400
                On Error Resume Next
                Err.Clear
                p.PaperSize = i
                If Err = 0 Then Console.WriteLine i & ": " & Format$(p.Width / 1440, "0.00") & " x " & Format$(p.Height / 1440, "0.00") & " in, " & Format$(p.Width / 56.6929, "0.0") & " x " & Format$(p.Height / 56.6929, "0.0") & " mm, area " & p.ScaleWidth & " x " & p.ScaleHeight
                On Error GoTo 0
            Next
        End If
    Next
End Sub
