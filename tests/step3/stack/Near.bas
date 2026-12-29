Attribute VB_Name = "Near"
' Library work in the handler of the innermost procedure, where little stack is left.
Option Console
Option Explicit
Private Done As Boolean
Private Sub Down(ByVal N As Long)
    Dim s As String, f As Integer, d As Double, c As Collection, k As Long
    On Error GoTo Oops
    Down N + 1
    Exit Sub
Oops:
    If Done Then Exit Sub
    Done = True
    s = Err.Number & " " & Err.Description & " " & Format$(1234.5678, "#,##0.00;;") & " " & Format$(#1/2/2003 4:05:06 AM#, "yyyy-mm-dd hh:nn:ss")
    Console.WriteLine s
    f = FreeFile
    Open "near28.txt" For Output As #f
    Print #f, s; Tab(70); "end"
    Close #f
    Open "near28.txt" For Input As #f
    Line Input #f, s
    Close #f
    Kill "near28.txt"
    Console.WriteLine Len(s) & " " & Dir$("near28.txt") & "."
    Set c = New Collection
    For k = 1 To 1000: c.Add CDec(k) / 7, "k" & k: Next
    Console.WriteLine c("k500") & " " & Join(Split("a,b,c", ","), "-") & " " & StrConv("abc def", vbProperCase) & " " & CDate("2001-02-03")
    Console.WriteLine Environ$("NONE28") & Pmt(0.1, 10, 1000) & " " & (CurDir$ <> "")
End Sub
Sub Main(): Console.Show
    Down 1
    Console.WriteLine "end " & Done
End Sub
