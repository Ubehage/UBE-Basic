Attribute VB_Name = "TEnd"
' What SIGTERM does to a program whose forms other threads use: run.sh.
Option Explicit
Public gQuiet As Boolean
Private Declare Function memcpy Lib "libc.so.6" (ByVal A As LongPtr, ByVal B As LongPtr, ByVal N As LongPtr) As LongPtr

Public Sub Say(ByVal What As String)
    Open "/dev/stdout" For Append As #1
    Print #1, What
    Close #1
End Sub

Private Sub Does(ByVal What As String)
    Dim n As Long, s(0 To 499) As String
    If InStr(What, "hidden") > 0 Then Load FEnd Else If InStr(What, "none") = 0 Then FEnd.Show
    If InStr(What, "box") > 0 Then MsgBox "a box", , "ThreadEnd"
    If InStr(What, "modal") > 0 Then FEnd.Hide: FEnd.Show vbModal
    If InStr(What, "error") > 0 Then Err.Raise 1000, , "nobody handles this"
    If InStr(What, "fault") > 0 Then memcpy 0, 0, 8
    ' (the signal comes while the C library works on the program's memory)
    If InStr(What, "memory") > 0 Then
        Do
            n = (n + 7) Mod 500
            s(n) = Space$((n * 37) Mod 3000)
            If n = 0 And InStr(What, "events") > 0 Then DoEvents
        Loop
    End If
    If InStr(What, "events") > 0 Then Do: DoEvents: Loop
    If InStr(What, "computes") > 0 Then Do: n = n Xor 1: Loop
End Sub

Public Sub Work()
    Does Command$
End Sub

' own: a worker does it all and Main waits, so the library's thread has the windows. main: Main has them, in DoEvents. one: Main does it alone.
Sub Main()
    Dim t As Thread, w As Single
    If InStr(Command$, "one") > 0 Then Does Command$: Exit Sub
    If InStr(Command$, "main") > 0 Then w = 1: gQuiet = True: Load FEnd: Unload FEnd: gQuiet = False      ' (it has had a form: they come back to it)
    Set t = CallNew Work
    If w > 0 Then
        Do While t.Running: DoEvents: Loop
    End If
    t.Wait
End Sub
