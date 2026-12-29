Attribute VB_Name = "More"
' SyncLock and PerThread: what threads leave behind (objects end on their own thread, nothing leaks, also for threads UBE did not start)
Option Explicit
#If Linux Then
Private Declare Function pthread_create Lib "libc.so.6" (ByRef Id As LongPtr, ByVal A As LongPtr, ByVal F As LongPtr, ByVal P As LongPtr) As Long
Private Declare Function pthread_join Lib "libc.so.6" (ByVal Id As LongPtr, ByVal R As LongPtr) As Long
#Else
Private Declare Function CreateThread Lib "kernel32" (ByVal A As LongPtr, ByVal S As LongPtr, ByVal F As LongPtr, ByVal P As LongPtr, ByVal C As Long, ByRef Id As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal H As LongPtr, ByVal Ms As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal H As LongPtr) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function K32GetProcessMemoryInfo Lib "kernel32" (ByVal H As LongPtr, ByRef P As Any, ByVal N As Long) As Long
#End If
Public WrongThread As Long, NotEmpty As Long, Ended As Long, Ran As Long
Public PerThread PtName As String
Private PerThread PtProbe As New Probe
Private PerThread PtBig As String
Private PerThread PtArr(1 To 3) As Variant
Private Function Memory() As LongLong
#If Linux Then
    Dim f As Integer, s As String, p() As String
    f = FreeFile
    Open "/proc/self/statm" For Input As #f
    Line Input #f, s
    Close #f
    p = Split(s, " ")
    Memory = CLngLng(p(1)) * 4096
#Else
    Dim p(0 To 8) As LongLong, r As Long
    r = K32GetProcessMemoryInfo(GetCurrentProcess(), p(0), 72)
    Memory = p(7)
#End If
End Function
Private Sub Use()
    Dim n As Long, i As Long
    PtBig = Space$(100000)
    For i = 1 To 3: PtArr(i) = String$(1000 * i, "x"): Next
    PtProbe.Made = App.ThreadID
    For i = 1 To 50
        SyncLock New Probe
            n = n + 1
        End SyncLock
    Next
    n = AtomicAdd(Ran, 1)
End Sub
Private Function Foreign(ByVal P As LongPtr) As Long
    Use
End Function
Private Sub Fail()
    Use
    Err.Raise 1234
End Sub
Private Sub Round()
    Dim t(1 To 4) As Thread, h As LongPtr, i As Long, id As Long
    For i = 1 To 3: Set t(i) = CallNew Use(): Next
    Set t(4) = CallNew Fail()
#If Linux Then
    i = pthread_create(h, 0, AddressOf Foreign, 0)
#Else
    h = CreateThread(0, 0, AddressOf Foreign, 0, 0, id)
#End If
    For i = 1 To 3: t(i).Wait: Next
    On Error Resume Next
    t(4).Wait
    If Err.Number <> 1234 Then Console.WriteLine "wrong error " & Err.Number
    On Error GoTo 0
#If Linux Then
    i = pthread_join(h, 0)
#Else
    i = WaitForSingleObject(h, -1): i = CloseHandle(h)
#End If
End Sub
Sub Main()
    Dim i As Long, a As LongLong, b As LongLong
    Console.Show
    For i = 1 To 20: Round: Next
    a = Memory()
    For i = 1 To 300: Round: Next
    b = Memory()
    Console.WriteLine "ran " & Ran & " ended " & Ended & " (" & Ran * 51 & ") wrong thread " & WrongThread & " not empty " & NotEmpty
    Console.WriteLine IIf(b - a < 20000000, "memory stays", "MEMORY GROWS")
End Sub
