Attribute VB_Name = "Hid"
Option Explicit
Option Console
' Hid program : runs it on a desktop that nobody sees, for a minute at most
Private Declare Function CreateDesktopW Lib "user32" (ByVal Name As LongPtr, ByVal Dev As LongPtr, ByVal Mode As LongPtr, ByVal Flags As Long, ByVal Access As Long, ByVal Sec As LongPtr) As LongPtr
Private Declare Function CreateProcessW Lib "kernel32" (ByVal app As LongPtr, ByVal cmd As LongPtr, ByVal a As LongPtr, ByVal b As LongPtr, ByVal inh As Long, ByVal fl As Long, ByVal env As LongPtr, ByVal dir As LongPtr, ByVal si As LongPtr, ByVal pi As LongPtr) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal h As LongPtr, ByVal ms As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal h As LongPtr, ByVal c As Long) As Long
Sub Main()
    Dim si(0 To 12) As LongLong, pi(0 To 2) As LongLong, n As String, c As String, r As Long, con As New Console
    con.Show
    n = "UbeHidden"
    If CreateDesktopW(StrPtr(n), 0, 0, 0, &H10000000, 0) = 0 Then con.WriteLine "no desktop": Exit Sub
    si(0) = 104: si(2) = StrPtr(n)
    c = Command$
    If CreateProcessW(0, StrPtr(c), 0, 0, 0, 0, 0, 0, VarPtr(si(0)), VarPtr(pi(0))) = 0 Then con.WriteLine "not started": Exit Sub
    If WaitForSingleObject(pi(0), 60000) <> 0 Then r = TerminateProcess(pi(0), 9): con.WriteLine "stopped"
    con.WriteLine "ran"
End Sub
