Attribute VB_Name = "AddrMain"
Option Explicit
' Step 4.10: AddressOf (00-foundations.md "AddressOf callbacks"; compiler/DESIGN.md "AddressOf"):
' callbacks called by the C library (qsort, bsearch) with numbers, ByRef numbers and ByRef Types, an
' Integer result widened for the C caller, Subs as callbacks, the address kept in variables and arrays
' and the same from every module, Err inside a callback, and callbacks on threads UBE did not start
' (each gets its own thread block, freed when the thread ends). The output is the same on both systems.

Public Type Rec
    Key As Long
    Tag As Long
End Type

#If Win32 Then
Private Declare Sub qsort Lib "msvcrt" (ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
Private Declare Function bsearch Lib "msvcrt" (Key As Long, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function QueueUserAPC Lib "kernel32" (ByVal Proc As LongPtr, ByVal Thread As LongPtr, ByVal Data As LongPtr) As Long
Private Declare Function GetCurrentThread Lib "kernel32" () As LongPtr
Private Declare Function SleepEx Lib "kernel32" (ByVal Milliseconds As Long, ByVal Alertable As Long) As Long
Private Declare Function CreateThread Lib "kernel32" (ByVal Attr As LongPtr, ByVal Stack As LongPtr, ByVal Start As LongPtr, _
    ByVal Param As LongPtr, ByVal Flags As Long, ByVal IdOut As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long
#Else
Private Declare Sub qsort Lib "libc.so.6" (ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr)
Private Declare Function bsearch Lib "libc.so.6" (Key As Long, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function pthread_once Lib "libc.so.6" (Control As Long, ByVal Proc As LongPtr) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ThreadOut As LongLong, ByVal Attr As LongPtr, ByVal Start As LongPtr, ByVal Arg As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Thread As LongLong, ByVal ResultOut As LongPtr) As Long
#End If

#If LONGRUN Then
Private Const ROUNDS As Long = 2000
#Else
Private Const ROUNDS As Long = 25
#End If
Private Const WORKERS As Long = 8

Private Calls As Long
Private SubRuns As Long
Private SubData As LongLong
Private Results(WORKERS - 1) As LongLong

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Ok Then
        Console.WriteLine What & ": ok"
    Else
        Console.WriteLine What & ": WRONG"
    End If
End Sub

Public Function CmpLong(ByRef A As Long, ByRef B As Long) As Long
    Calls = Calls + 1
    If A < B Then
        CmpLong = -1
    ElseIf A > B Then
        CmpLong = 1
    End If
End Function

' Integer: -1 must reach the C caller as a 32-bit -1
Private Function CmpDown(ByRef A As Long, ByRef B As Long) As Integer
    If A > B Then
        CmpDown = -1
    ElseIf A < B Then
        CmpDown = 1
    End If
End Function

Private Function CmpRec(ByRef A As Rec, ByRef B As Rec) As Long
    CmpRec = A.Key - B.Key
End Function

' Err inside a callback: the thread's own Err, handled there
Private Function CmpErr(ByRef A As Long, ByRef B As Long) As Long
    On Error Resume Next
    Err.Raise 1000 + A
    If Err.Number <> 1000 + A Then Calls = -1000000
    Err.Clear
    CmpErr = A - B
End Function

#If Win32 Then
Private Sub OnApc(ByVal Data As LongLong)
    SubRuns = SubRuns + 1
    SubData = Data
End Sub
#Else
Private Sub OnOnce()
    SubRuns = SubRuns + 1
    SubData = 7
End Sub
#End If

' The start of a thread UBE did not start: strings, Err and an object on that thread.
#If Win32 Then
Private Function Worker(ByVal Arg As LongLong) As Long
#Else
Private Function Worker(ByVal Arg As LongLong) As LongLong
#End If
    Dim s As String, i As Long, b As AddrBox
    On Error Resume Next
    Err.Raise 2000 + Arg
    If Err.Number <> 2000 + Arg Then Exit Function
    On Error GoTo 0
    Set b = New AddrBox
    For i = 1 To 50
        b.Value = b.Value & CStr(Arg)
    Next
    s = b.Value
    Set b = Nothing
    Results(Arg) = Results(Arg) + Len(s) + 1000 * Arg
    Worker = 1
End Function

Private Function Sorted(ByRef V() As Long) As String
    Dim i As Long, s As String
    For i = LBound(V) To UBound(V)
        If i > LBound(V) Then s = s & " "
        s = s & CStr(V(i))
    Next
    Sorted = s
End Function

Private Sub RunWorkers()
    Dim r As Long, k As Long
#If Win32 Then
    Dim h(WORKERS - 1) As LongPtr
    For r = 1 To ROUNDS
        For k = 0 To WORKERS - 1
            h(k) = CreateThread(0, 0, AddressOf Worker, k, 0, 0)
        Next
        For k = 0 To WORKERS - 1
            WaitForSingleObject h(k), -1
            CloseHandle h(k)
        Next
    Next
#Else
    Dim t(WORKERS - 1) As LongLong
    For r = 1 To ROUNDS
        For k = 0 To WORKERS - 1
            pthread_create t(k), 0, AddressOf Worker, k
        Next
        For k = 0 To WORKERS - 1
            pthread_join t(k), 0
        Next
    Next
#End If
End Sub

Sub Main(): Console.Show
    Dim v(7) As Long, i As Long, p As LongPtr, ps(2) As LongPtr, found As LongPtr, key As Long
    Dim recs(3) As Rec, ok As Boolean

    ' qsort with a ByRef Long compare
    v(0) = 42: v(1) = -7: v(2) = 13: v(3) = 0: v(4) = 99: v(5) = 13: v(6) = -100: v(7) = 5
    qsort VarPtr(v(0)), 8, 4, AddressOf CmpLong
    Console.WriteLine Sorted(v)
    Check "compare called", Calls > 0
    ' bsearch with the same compare, the address from a variable
    p = AddressOf CmpLong
    key = 42
    found = bsearch(key, VarPtr(v(0)), 8, 4, p)
    Check "bsearch found 42", found = VarPtr(v(6))
    key = 43
    Check "bsearch misses 43", bsearch(key, VarPtr(v(0)), 8, 4, p) = 0
    ' an Integer result
    qsort VarPtr(v(0)), 8, 4, AddressOf CmpDown
    Console.WriteLine Sorted(v)
    ' Types ByRef
    recs(0).Key = 30: recs(0).Tag = 3
    recs(1).Key = 10: recs(1).Tag = 1
    recs(2).Key = 40: recs(2).Tag = 4
    recs(3).Key = 20: recs(3).Tag = 2
    qsort VarPtr(recs(0)), 4, 8, AddressOf CmpRec
    Console.WriteLine recs(0).Tag & " " & recs(1).Tag & " " & recs(2).Tag & " " & recs(3).Tag
    ' Err in a callback
    Calls = 0
    qsort VarPtr(v(0)), 8, 4, AddressOf CmpErr
    Console.WriteLine Sorted(v)
    Check "Err inside the callback", Calls = 0
    Check "Err after the callbacks", Err.Number = 0
    ' the same address everywhere
    ps(0) = AddressOf CmpLong
    ps(1) = AddressOf AddrMain.CmpLong
    ps(2) = AddrTwo.CmpLongAddress()
    Check "same address in this module", ps(0) = ps(1) And ps(0) = p
    Check "same address from another module", ps(2) = p
    Check "different procedures differ", AddressOf CmpDown <> p And AddressOf CmpRec <> AddressOf CmpDown
    Check "not zero", p <> 0
    Check "AddrTwo's own callback", AddrTwo.SortWithOwn() = "1 2 3"
    ' a Sub as callback
#If Win32 Then
    QueueUserAPC AddressOf OnApc, GetCurrentThread(), 7
    SleepEx 0, 1
#Else
    Dim once As Long
    pthread_once once, AddressOf OnOnce
    pthread_once once, AddressOf OnOnce
#End If
    Check "Sub callback ran once", SubRuns = 1 And SubData = 7
    ' threads UBE did not start
    RunWorkers
    ok = True
    For i = 0 To WORKERS - 1
        If Results(i) <> ROUNDS * (50 * Len(CStr(i)) + 1000 * i) Then ok = False
    Next
    Check "foreign threads", ok
    Console.WriteLine "done"
End Sub
