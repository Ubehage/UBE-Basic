Attribute VB_Name = "Starter"
' Starts Shown.exe with command lines that a shell would change: %E is the program with its folder. (Windows)
Option Explicit

Private Type STARTUPINFO
    cb As Long
    lpReserved As LongPtr
    lpDesktop As LongPtr
    lpTitle As LongPtr
    n(1 To 8) As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As LongPtr
    h(1 To 3) As LongPtr
End Type
Private Type PROCESS_INFORMATION
    hProcess As LongPtr
    hThread As LongPtr
    dwProcessId As Long
    dwThreadId As Long
End Type
Private Declare Function CreateProcessW Lib "kernel32" (ByVal App As LongPtr, ByVal Cmd As LongPtr, ByVal A As LongPtr, ByVal B As LongPtr, ByVal Inherit As Long, _
    ByVal Flags As Long, ByVal Env As LongPtr, ByVal Dir As LongPtr, Si As STARTUPINFO, Pi As PROCESS_INFORMATION) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal h As LongPtr, ByVal ms As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal h As LongPtr) As Long

Sub Main()
    Dim t As Variant, c As String, si As STARTUPINFO, pi As PROCESS_INFORMATION, exe As String, f As Integer, k As Integer, line As String
    Dim lines As New Collection
    exe = App.Path & "\Shown.exe"
    If Dir$(App.Path & "\Shown.txt") <> "" Then Kill App.Path & "\Shown.txt"
    For Each t In Array("%E", "%E ", "%E  ", """%E""", """%E"" ", """%E""  ", "%E a", "%E   a", "%E a   ", "%E   a   b   ", """%E""   a  ", """%E""a", _
        "%E" & vbTab & "a", "%E " & vbTab & "a", "%E a" & vbTab, "%E" & vbTab, "%E " & vbTab, """%E""" & vbTab & " a", "%E ""a b""", "%E  ""a b""  ", "%E """"", "%E a""b c""d", _
        "%E ""a\""b""", " %E a", "x", "x ", "", " ", "  a", """", """x", """x y"" z", "%E " & ChrW$(230) & ChrW$(248))
        c = Replace(t, "%E", exe) & vbNullChar
        si.cb = LenB(si)
        If CreateProcessW(StrPtr(exe), StrPtr(c), 0, 0, 0, 0, 0, 0, si, pi) = 0 Then
            lines.Add "not started"
        Else
            WaitForSingleObject pi.hProcess, 10000
            CloseHandle pi.hProcess: CloseHandle pi.hThread
            lines.Add Replace(t, vbTab, "<tab>")
        End If
    Next
    f = FreeFile: Open App.Path & "\Shown.txt" For Input As #f
    k = FreeFile: Open App.Path & "\results.txt" For Output As #k
    For Each t In lines
        If t <> "not started" Then Line Input #f, line Else line = ""
        Print #k, "{" & t & "} -> " & Replace(Replace(line, vbTab, "<tab>"), exe, "%E")
    Next
    Close
End Sub
