Attribute VB_Name = "Declares"
Option Explicit
' Step 3.5: Declare in programs (00-foundations.md "Declare statements"): the library is loaded at the
' first call, the errors of a missing library or entry, Err.LastDllError, values and Types ByRef, an
' Alias, and the first call made by several threads at once. The output is the same on both systems.

#If Win32 Then
Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function Scale3 Lib "kernel32" Alias "MulDiv" (ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (Frequency As LongLong) As Long
Private Declare Sub GetSystemTime Lib "kernel32" (st As SYSTEMTIME)
Private Declare Sub SetLastError Lib "kernel32" (ByVal Code As Long)
Private Declare Function lstrlenW Lib "kernel32" (ByVal Text As LongPtr) As Long
Private Declare Function NoLibrary Lib "ube_no_such_library_77" () As Long
Private Declare Function NoEntry Lib "kernel32" Alias "UbeNoSuchEntry77" () As Long
Private Declare Function NoFolder Lib "C:\ube_no_such_folder_77\x.dll" () As Long
Private Declare Function BadOrdinal Lib "kernel32" Alias "#x1" () As Long
#Else
Private Type TimeVal
    Sec As LongLong
    USec As LongLong
End Type
Private Declare Function GetCurrentProcessId Lib "libc.so.6" Alias "getpid" () As Long
Private Declare Function labs Lib "libc.so.6" (ByVal n As LongLong) As LongLong
Private Declare Function CTime Lib "libc.so.6" Alias "time" (t As LongLong) As LongLong
Private Declare Function gettimeofday Lib "libc.so.6" (tv As TimeVal, ByVal tz As LongPtr) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal fd As Long) As Long
Private Declare Function memchr Lib "libc.so.6" (ByVal Text As LongPtr, ByVal Ch As Long, ByVal Count As LongLong) As LongPtr
Private Declare Function NoLibrary Lib "ube_no_such_library_77" () As Long
Private Declare Function NoEntry Lib "libc.so.6" Alias "UbeNoSuchEntry77" () As Long
Private Declare Function NoFolder Lib "/ube_no_such_folder_77/x.so" () As Long
Private Declare Function BadOrdinal Lib "libc.so.6" Alias "#x1" () As Long
#End If

Private ThreadsDone As Long
Private ThreadBad As Long

Sub Main(): Console.Show
    Dim ok As Boolean, f As LongLong, t As LongLong, k As Long, s As String
#If Win32 Then
    Dim st As SYSTEMTIME
#Else
    Dim tv As TimeVal
#End If
    Console.WriteLine "pid " & (GetCurrentProcessId() > 0)
#If Win32 Then
    Console.WriteLine "scale " & Scale3(6, 7, 2)
    ok = QueryPerformanceFrequency(f) <> 0 And f > 0
    Console.WriteLine "byref " & ok
    GetSystemTime st
    Console.WriteLine "type " & (st.wYear >= 2026 And st.wMonth >= 1 And st.wMonth <= 12)
    SetLastError 1234
    Console.WriteLine "lastdllerror " & (Err.LastDllError = 1234)
    Console.WriteLine "address " & lstrlenW(StrPtr("hello"))
#Else
    Console.WriteLine "scale " & labs(-21)
    t = CTime(f)
    ok = t > 0 And f = t
    Console.WriteLine "byref " & ok
    k = gettimeofday(tv, 0)
    Console.WriteLine "type " & (k = 0 And tv.Sec >= t - 5 And tv.USec >= 0 And tv.USec < 1000000)
    k = CClose(-1)
    Console.WriteLine "lastdllerror " & (Err.LastDllError = 9)
    s = "hello"
    Console.WriteLine "address " & (memchr(StrPtr(s), 111, 10) - StrPtr(s)) \ 2 + 1    ' "o" is the 5th
#End If
    Err.Clear
    Console.WriteLine "cleared " & Err.LastDllError
    Console.WriteLine "no library " & Try(1)
    Console.WriteLine "no entry " & Try(2)
    Console.WriteLine "no folder " & Try(3)
    Console.WriteLine "bad ordinal " & (Try(4) = 452)
    Console.WriteLine "again " & Try(1)
    For k = 1 To 8
        CallNew Worker(k)
    Next
End Sub

Function Try(ByVal K As Long) As Long
    Dim n As Long
    On Error GoTo Failed
    Select Case K
    Case 1: n = NoLibrary()
    Case 2: n = NoEntry()
    Case 3: n = NoFolder()
    Case 4: n = BadOrdinal()
    End Select
    Exit Function
Failed:
    Try = Err.Number
End Function

' The first call of a Declare from several threads at once.
Sub Worker(ByVal Id As Long)
    Dim k As Long
    For k = 1 To 100
#If Win32 Then
        If Scale3(Id, 10, 5) <> Id * 2 Then AtomicAdd ThreadBad, 1
#Else
        If labs(-Id) <> Id Then AtomicAdd ThreadBad, 1
#End If
    Next
    If AtomicAdd(ThreadsDone, 1) = 8 Then Console.WriteLine "threads " & ThreadBad
End Sub
