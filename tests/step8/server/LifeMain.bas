Attribute VB_Name = "LifeMain"
Option Explicit
' When does the program of an ActiveX EXE start, and when does it end?

Private Declare Function OpenProcess Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal h As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal h As LongPtr, ByVal Code As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal h As LongPtr) As Long
Private mCount As Long, mBad As Long

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    mCount = mCount + 1
    If CStr(Got) <> CStr(Wanted) Then mBad = mBad + 1: Console.WriteLine "WRONG " & What & ": got <" & Got & ">, wanted <" & Wanted & ">"
End Sub

Private Function Opened(ByVal Id As Long) As LongPtr
    Opened = OpenProcess(&H100001, 0, Id)            ' SYNCHRONIZE, PROCESS_TERMINATE
End Function

Private Function EndsWithin(ByVal h As LongPtr, ByVal Milliseconds As Long) As Boolean
    EndsWithin = (WaitForSingleObject(h, Milliseconds) = 0)
End Function

Sub Main()
    Dim a As Life, b As Life, x As Alone, y As Alone, h As LongPtr, g As LongPtr, c As Collection, o As Object, t As Double, id As Double
    Console.Show
    Set a = New Life
    h = Opened(a.Process)
    Check "StartMode", a.StartMode, vbSModeAutomation
    Set b = New Life
    Check "one program for all", a.Process = b.Process, True
    Check "not this one", a.StartMode = App.StartMode, False
    Set a = Nothing
    Check "still held", EndsWithin(h, 700), False
    Set a = b.Other
    Set b = Nothing
    Check "held by an object it made itself", EndsWithin(h, 700), False
    a.HoldSelf
    Set c = a.Numbers
    Set a = Nothing
    Check "held by a Collection", EndsWithin(h, 700), False
    Check "that still works", c(1) + c(2), 12
    Set c = Nothing
    Check "ends", EndsWithin(h, 3000), True
    CloseHandle h

    Set a = New Life
    h = Opened(a.Process)
    a.KeepFor 2000
    Set a = Nothing
    Check "a form keeps it", EndsWithin(h, 1000), False
    Set a = New Life
    g = Opened(a.Process)
    Check "and it is used again", EndsWithin(h, 0), False
    Set a = Nothing
    Check "ends with its form", EndsWithin(h, 4000), True
    CloseHandle h: CloseHandle g

    Set x = New Alone: Set y = New Alone
    Check "SingleUse", x.Process = y.Process, False
    h = Opened(x.Process): g = Opened(y.Process)
    Set x = Nothing
    Check "SingleUse ends", EndsWithin(h, 3000), True
    Check "the other one lives", EndsWithin(g, 300), False
    Set y = Nothing
    Check "the other one ends", EndsWithin(g, 3000), True
    CloseHandle h: CloseHandle g

    Set o = CreateObject("UbeFar.Life")
    h = Opened(o.Process)
    TerminateProcess h, 1
    Check "killed", EndsWithin(h, 3000), True
    CloseHandle h
    On Error Resume Next
    id = o.Process
    Check "error of a program that is gone", Err.Number, 462
    Err.Clear
    Set o = Nothing
    On Error GoTo 0
    Set o = CreateObject("UbeFar.Life")
    Check "and a new one", o.StartMode, 1
    Set o = Nothing

    id = Shell(App.Path & "\UbeFar.exe")
    h = Opened(id)
    If h <> 0 Then Check "started by hand, without a form", EndsWithin(h, 3000), True: CloseHandle h
    t = Timer
    For id = 1 To 300
        Set a = New Life
        If a.StartMode <> 1 Then mBad = mBad + 1
        If id Mod 30 = 0 Then Set a = Nothing
    Next
    Console.WriteLine "300 objects in " & Format$(Timer - t, "0.0") & " s"
    Console.WriteLine mCount & " checks, " & mBad & " wrong"
End Sub
