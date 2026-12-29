Attribute VB_Name = "Threads28"
' Error 28 on several threads at once, each again and again; threads started by the system; an error 28 nobody handles in a thread.
Option Console
Option Explicit
#If Win64 Then
Private Declare Function CreateThread Lib "kernel32" (ByVal A As LongPtr, ByVal Size As LongPtr, ByVal Entry As LongPtr, ByVal P As LongPtr, ByVal Flags As Long, ByVal Id As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal H As LongPtr, ByVal Ms As Long) As Long
#Else
Private Declare Function pthread_attr_init Lib "libc.so.6" (ByVal Attr As LongPtr) As Long
Private Declare Function pthread_attr_setstacksize Lib "libc.so.6" (ByVal Attr As LongPtr, ByVal Size As LongPtr) As Long
Private Declare Function pthread_create Lib "libc.so.6" (ByVal T As LongPtr, ByVal A As LongPtr, ByVal Entry As LongPtr, ByVal P As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal T As LongPtr, ByVal R As LongPtr) As Long
#End If

Private Good As Long
Private Depth(1 To 3) As Long

Private Function Down(ByVal S As String, ByVal V As Variant, ByRef N As Long) As String
    Dim t As String, a(0 To 3) As String
    N = N + 1
    t = Left$(S, 5) & N
    a(2) = t
    Down = Down(t, a, N) & "x"
End Function

Private Function Work(ByVal Rounds As Long) As Long
    Dim i As Long, n As Long, s As String
    On Error GoTo Oops
    For i = 1 To Rounds
        n = 0
        s = Down("a", 5, n)
Again:
    Next
    Exit Function
Oops:
    If Err.Number = 28 And n > 10000 Then AtomicAdd Good, 1: Work = Work + 1
    Resume Again
End Function

Private Function Foreign(ByVal Which As LongLong) As Long
    Dim n As Long, s As String, k As Long
    On Error Resume Next
    For k = 1 To 5
        n = 0
        Err.Clear
        s = Down("f", 1, n)
        If Err.Number = 28 Then AtomicAdd Good, 1
    Next
    Depth(Which) = n
End Function

Private Sub Lost()
    Dim n As Long
    Down "x", 1, n
End Sub

Sub Main(): Console.Show
    Dim t(1 To 8) As Thread, i As Long, sum As Long, u As Thread, h As LongPtr, k As Long, size As LongPtr, rc As Long
    For i = 1 To 8
        Set t(i) = CallNew Work(10)
    Next
    sum = Work(10)
    For i = 1 To 8
        t(i).Wait
        sum = sum + t(i).Result
    Next
    Console.WriteLine "caught " & sum & " " & Good
    Good = 0
    For i = 1 To 3
        size = Choose(i, 262144, 1048576, 4194304)
#If Win64 Then
        h = CreateThread(0, size, AddressOf Foreign, i, 65536, 0)
        rc = WaitForSingleObject(h, 20000)
#Else
        Dim a(0 To 7) As LongLong
        rc = pthread_attr_init(VarPtr(a(0)))
        rc = pthread_attr_setstacksize(VarPtr(a(0)), size)
        rc = pthread_create(VarPtr(h), VarPtr(a(0)), AddressOf Foreign, i)
        rc = pthread_join(h, 0)
#End If
        Console.WriteLine "thread of the system, " & size & ": " & Good & ", deeper than the one before: " & (Depth(i) > k * 2) & " " & (Depth(i) > 100)
        k = Depth(i)
    Next
    Set u = CallNew Lost()
    On Error Resume Next
    u.Wait
    Console.WriteLine "Wait: " & Err.Number & " " & Err.Description
    On Error GoTo 0
    CallNew Lost()
    Console.WriteLine "end of Main"
End Sub
