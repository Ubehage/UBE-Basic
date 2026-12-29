Attribute VB_Name = "OldMain"
Option Explicit

' A form with a control of a 32-bit library, and one of a library that is nowhere: the compiler warns and makes the program, and the form
' gives error 339 when it loads.
Public Sub Main()
    Dim s As String, n As Long
    LogName = "Old.txt"
    On Error Resume Next
    OldForm.Show
    n = Err.Number: s = Err.Description
    On Error GoTo 0
    Check "number", CStr(n), "339"
    Check "names the file", CStr(InStr(1, s, "mscomctl.ocx", vbTextCompare) > 0), "True"
    Say s
    Say Good & " good, " & Wrong & " wrong"
End Sub
