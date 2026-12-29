Attribute VB_Name = "SysDebug"
' The pipe and the shared memory between a debug build and the debugger (DebugTalk; compiler/DESIGN.md "The debugger").
Option Explicit

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, _
    ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, _
    ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBytes As Long, _
    ByVal lpRead As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBytes As Long, _
    ByVal lpWritten As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function OpenFileMappingW Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hMap As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwHigh As Long, ByVal dwLow As Long, _
    ByVal nBytes As LongPtr) As LongPtr
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function WaitNamedPipeW Lib "kernel32" (ByVal lpName As LongPtr, ByVal nTimeOut As Long) As Long
Private Declare Function AllowSetForegroundWindow Lib "user32" (ByVal dwProcessId As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Const READ_AND_WRITE As Long = &HC0000000
Private Const FILE_MAP_WRITE As Long = 2

' The pipe Name, or 0 when no debugger listens there.
Public Function SysDebugOpen(ByVal Name As String) As LongLong
    Dim h As LongLong, k As Long
    For k = 1 To 100
        h = CreateFileW(StrPtr(Name), READ_AND_WRITE, 0, 0, 3, 0, 0)
        If h <> -1 Then SysDebugOpen = h: Exit Function
        If WaitNamedPipeW(StrPtr(Name), 100) = 0 Then Sleep 20
    Next
End Function

Private Function Move(ByVal Pipe As LongLong, ByVal At As LongLong, ByVal Bytes As LongLong, ByVal Reading As Boolean) As Boolean
    Dim n As Long, ok As Long
    Do While Bytes > 0
        If Reading Then ok = ReadFile(Pipe, At, Bytes, VarPtr(n), 0) Else ok = WriteFile(Pipe, At, Bytes, VarPtr(n), 0)
        If ok = 0 Or n = 0 Then Exit Function
        At = At + n
        Bytes = Bytes - n
    Loop
    Move = True
End Function

Public Function SysDebugSend(ByVal Pipe As LongLong, ByVal Text As String) As Boolean
    Dim n As Long
    n = StrLenB(StrPtr(Text))
    If Not Move(Pipe, VarPtr(n), 4, False) Then Exit Function
    SysDebugSend = Move(Pipe, StrPtr(Text), n, False)
End Function

Public Function SysDebugReceive(ByVal Pipe As LongLong, ByRef Text As String) As Boolean
    Dim n As Long, s As LongLong
    If Not Move(Pipe, VarPtr(n), 4, True) Then Exit Function
    s = StrAlloc(n)
    SysDebugReceive = Move(Pipe, s, n, True)
    Text = StrTake(s)
End Function

' The memory Name of the debugger, or 0.
Public Function SysDebugMap(ByVal Name As String, ByVal Bytes As LongLong) As LongLong
    Dim h As LongLong
    h = OpenFileMappingW(FILE_MAP_WRITE, 0, StrPtr(Name))
    If h = 0 Then Exit Function
    SysDebugMap = MapViewOfFile(h, FILE_MAP_WRITE, 0, 0, Bytes)
    CloseHandle h
End Function

Public Function SysDebugProcess() As Long
    SysDebugProcess = GetCurrentProcessId()
End Function

' The program stops: the debugger may take the focus from it.
Public Sub SysDebugYield()
    Dim rc As Long
    rc = AllowSetForegroundWindow(-1)                   ' ASFW_ANY
End Sub

' A short wait of a thread while another one is stopped.
Public Sub SysDebugWait()
    Sleep 2
End Sub
