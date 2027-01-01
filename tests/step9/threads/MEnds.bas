Attribute VB_Name = "MEnds"
' The system wants the program to end while several threads have forms. See README.md.
Option Explicit
#If Linux Then
Private Declare Function getpid Lib "libc.so.6" () As Long
Private Declare Function kill Lib "libc.so.6" (ByVal Process As Long, ByVal Signal As Long) As Long
#Else
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare PtrSafe Function EnumWindows Lib "user32" (ByVal Proc As LongPtr, ByVal L As LongPtr) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef Process As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private mTops(0 To 99) As LongPtr, mTopCount As Long
#End If
Private mGate As New Collection, mFirst As Double, mThere As Long

Public Sub Say(ByVal Text As String)
    SyncLock mGate
        Open "Ends.txt" For Append As #1
        Print #1, Format$(Int(Timer - mFirst + 0.3)) & " s: " & Text
        Close #1
    End SyncLock
End Sub

' A thread with a form: kind 1 waits for its events, 2 refuses once, 3 computes and never looks.
Public Sub Has(ByVal Name As String, ByVal Kind As Long)
    Dim f As FEnds
    Set f = New FEnds
    f.Caption = Name
    f.Tag = App.ThreadID
    f.Refuses = (Kind = 2)
    f.Show
    DoEvents
    AtomicAdd mThere, 1
    Do While Kind = 3: Loop
End Sub

#If Not Linux Then
Private Function OneTop(ByVal hWnd As LongPtr, ByVal L As LongPtr) As Long
    Dim p As Long
    GetWindowThreadProcessId hWnd, p
    If p = GetCurrentProcessId() And mTopCount < 100 Then mTops(mTopCount) = hWnd: mTopCount = mTopCount + 1
    OneTop = 1
End Function
#End If

' As Windows does it, with every window of the program that has no parent, at the end of a session, on Linux a signal.
Private Sub TheSystemEnds()
#If Linux Then
    Dim k As Long
    k = kill(getpid(), 15)
#Else
    Dim k As Long, ok As Boolean
    k = EnumWindows(AddressOf OneTop, 0)
    ok = True
    For k = 0 To mTopCount - 1
        If SendMessageW(mTops(k), &H11, 0, 0) = 0 Then ok = False: Exit For
    Next
    For k = 0 To mTopCount - 1: k = k + 0 * SendMessageW(mTops(k), &H16, -CLng(ok), 0): Next
#End If
End Sub

Sub Main()
    Dim t As Double
    mFirst = Timer
    Open "Ends.txt" For Output As #1
    Close #1
    CallNew Has("first", 1)
    CallNew Has("second", IIf(Trim$(Command$) = "stays", 2, IIf(Trim$(Command$) = "busy", 3, 1)))
    Has "main", 1
    Do While AtomicAdd(mThere, 0) < 3: DoEvents: Loop
    Say "three threads have a form each"
    TheSystemEnds
    t = Timer
    Do While Timer - t < 2 Or (Trim$(Command$) <> "stays" And Timer - t < 20): DoEvents: Loop
    Say "the program is still there, with forms: " & Forms.Count
    Do While Forms.Count > 0: Unload Forms(0): Loop
    Say "end"
End Sub
