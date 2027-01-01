Attribute VB_Name = "Asked"
' What the debugger asks the stopped program for: tips run nothing, and a value that does not come is broken off (asked.txt).
Option Explicit

#If Win32 Then
Private Declare Sub Rest Lib "kernel32" Alias "Sleep" (ByVal Milliseconds As Long)
#Else
Private Declare Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
#End If

Public Count As Long
Public Lazy As New Sleeper
Public Gate As New Collection

Public Sub Main()
    Dim s As New Sleeper, never As Sleeper, n As Long, list(1 To 3) As Long, name As String, c As Collection, v As Variant, t As Thread
    n = 5: list(2) = 22: name = "Ube"
    Set c = New Collection
    c.Add "one", "first"
    Set v = s
    s.Plain = 7
    Count = 0
    Set t = CallNew Holder
    Do Until Count = 1: Loop
    Count = 0
    Debug.Print "here"
    Debug.Print Count; n; name; c.Count; s.Plain
    Count = -1
    t.Wait
    Debug.Print "over"
End Sub

' Has the lock while the program is stopped.
Public Sub Holder()
    SyncLock Gate
        Count = 1
        Do Until Count = -1: Loop
    End SyncLock
End Sub

Public Function Counted() As Long
    Count = Count + 1
    Counted = Count
End Function

Public Function Endless() As Long
    Dim text As String
    text = "kept"
    Do
        Endless = Endless + 1
    Loop
End Function

' No handler of the program takes it.
Public Function Stubborn() As Long
    Dim o As New Sleeper
    On Error Resume Next
    o.Plain = 3
    Do
        Stubborn = Endless()
        Count = Count + 100
    Loop
End Function

Public Function Locked() As Long
    SyncLock Gate
        Locked = 1
    End SyncLock
End Function

' No statement comes here for a while: this cannot be broken off.
Public Function Asleep() As Long
#If Win32 Then
    Rest 2500
#Else
    Dim n As Long
    n = usleep(2500000)
#End If
    Asleep = 3
End Function

Public Function Quick() As Long
    Quick = 42
End Function
