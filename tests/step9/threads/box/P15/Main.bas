Attribute VB_Name = "Main"
Option Explicit
#If Linux Then
#Else
Private Declare Function GetProcessHandleCount Lib "kernel32" (ByVal P As LongPtr, ByRef N As Long) As Long
Private Declare Function GetGuiResources Lib "user32" (ByVal P As LongPtr, ByVal K As Long) As Long
#End If
Private mGate As New Mutex, mFree As Long
Sub Main()
    TkStart "P15", 90
    FMain.Show
    CallNew Boss()
End Sub
Function Handles() As String
    #If Linux Then
        Dim N As Long, D As String
        D = Dir$("/proc/self/fd/*", 7)
        Do While D <> "": N = N + 1: D = Dir$: Loop
        Handles = N
    #Else
        Dim H As Long
        GetProcessHandleCount -1, H
        Handles = H & " gdi " & GetGuiResources(-1, 0) & " user " & GetGuiResources(-1, 1)
    #End If
End Function
Sub AddOne()
    SyncLock mGate
        FMain.lblA.Caption = FMain.lblA.Caption + 1
    End SyncLock
End Sub
Sub AddFree()
    SyncLock mGate
        FMain.lblB.Caption = FMain.lblB.Caption + 1
    End SyncLock
    AtomicAdd mFree, 1
End Sub
Sub Boss()
    Dim J(1 To 50) As Thread, i As Long, R As Long, T As Double
    WaitForm "P15 short threads"
    For R = 1 To 30
        For i = 1 To 50: Set J(i) = CallNew AddOne(): Next i
        For i = 1 To 50: J(i).Wait: Set J(i) = Nothing: Next i
        If R Mod 10 = 0 Or R = 1 Then Note ":: handles after " & R * 50 & ": " & Handles()
    Next R
    CheckIs FMain.lblA.Caption, "1500", "1500 threads"
    For R = 1 To 3
    For i = 1 To 300: CallNew AddFree(): Next i
    T = Timer
    Do While AtomicAdd(mFree, 0) < 300 * R And Timer - T < 30: Pause 20: Loop
    CheckIs FMain.lblB.Caption, CStr(300 * R), "300 threads without an object"
    Pause 1500: Note ":: handles after free threads " & 300 * R & ": " & Handles()
    Next R
    Pause 500
    Note ":: handles at the end: " & Handles()
    Unload FMain
    TkDone
End Sub
