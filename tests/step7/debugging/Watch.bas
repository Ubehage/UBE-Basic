Attribute VB_Name = "Watch"
' A small debugger (Windows): runs the program of its command line and shows what that writes to the debug output, where it
' stops, and its exit code. For DebugUse.bas made with -debug.
Option Explicit
Option Console

Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, _
    ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, _
    ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, _
    ByVal lpStartupInfo As LongPtr, ByVal lpProcessInformation As LongPtr) As Long
Private Declare Function WaitForDebugEventEx Lib "kernel32" (ByVal lpDebugEvent As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Function ContinueDebugEvent Lib "kernel32" (ByVal dwProcessId As Long, ByVal dwThreadId As Long, ByVal dwContinueStatus As Long) As Long
Private Declare Function ReadProcessMemory Lib "kernel32" (ByVal hProcess As LongPtr, ByVal lpBaseAddress As LongPtr, _
    ByVal lpBuffer As LongPtr, ByVal nSize As LongPtr, ByRef lpNumberOfBytesRead As LongPtr) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal uExitCode As Long) As Long

Private Type DebugEvent
    Code As Long
    ProcessId As Long
    ThreadId As Long
    Room As Long
    First As LongLong           ' the text's address, the exception's or the exit code
    Second As Long
    Rest(0 To 40) As LongLong
End Type

Sub Main()
    Dim start(0 To 25) As Long, info(0 To 5) As Long, cmd As String, e As DebugEvent, hProcess As LongPtr
    Dim b() As Integer, n As Long, got As LongPtr, s As String, i As Long, how As Long, stops As Long, line As String
    Console.Show
    cmd = Command$
    start(0) = 104
    If CreateProcessW(0, StrPtr(cmd), 0, 0, 1, 2, 0, 0, VarPtr(start(0)), VarPtr(info(0))) = 0 Then Console.WriteLine "not started": Exit Sub
    hProcess = info(0)
    Do
        If WaitForDebugEventEx(VarPtr(e), 20000) = 0 Then Console.WriteLine "nothing for 20 seconds": TerminateProcess hProcess, 9: Exit Sub
        how = &H10002
        Select Case e.Code
        Case 1
            If (e.First And &HFFFFFFFF^) = &H80000003^ Then
                stops = stops + 1
                If stops > 1 Then Console.WriteLine "stopped in the debugger"      ' (the first is the system's own)
            Else
                how = &H80010001
            End If
        Case 5
            Console.WriteLine "exit code " & (e.First And &HFFFFFFFF^)
        Case 8
            n = ((e.Second \ 65536) And &HFFFF&) \ 2         ' (it is given in bytes)
            If (e.Second And 1) = 0 Then
                Console.WriteLine "(a text that is not Unicode)"
            ElseIf n > 0 Then
                ReDim b(0 To n)
                If ReadProcessMemory(hProcess, e.First, VarPtr(b(0)), n * 2, got) <> 0 Then
                    s = ""
                    For i = 0 To n - 1
                        If b(i) <> 0 Then s = s & ChrW$(b(i))
                    Next
                    Console.WriteLine "[" & Replace(Replace(s, vbCr, "\r"), vbLf, "\n") & "]"
                End If
            End If
        End Select
        ContinueDebugEvent e.ProcessId, e.ThreadId, how
    Loop Until e.Code = 5
End Sub
