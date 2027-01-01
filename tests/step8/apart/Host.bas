Attribute VB_Name = "HostMain"
' Uses the three libraries (README.md) from several threads, not registered. Writes Host.txt.
Option Explicit
#If Linux Then
#Else
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetGuiResources Lib "user32" (ByVal hProcess As LongPtr, ByVal uiFlags As Long) As Long
#End If
Private mGood As Long, mWrong As Long
Private mTold(0 To 7, 0 To 63) As Long
Private mSaid(0 To 63) As String, mIds(0 To 63) As Long
Private mCell As Object

Private Sub Say(ByVal S As String)
    Open App.Path & "/Host.txt" For Append As #1
    Print #1, S
    Close #1
    Console.WriteLine S
End Sub

Private Sub Check(ByVal What As String, ByVal Got As String, ByVal Wanted As String)
    If Got = Wanted Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Say "WRONG " & What & ": " & Got & ", not " & Wanted
End Sub

Public Sub Lane(ByVal Project As String, ByVal K As Long, ByVal Leaves As Boolean)
    Dim o As Object, i As Long, t As Single
    On Error GoTo Failed
    Set o = CreateObject(Project & ".Cell")
    mIds(K) = App.ThreadID
    For i = 1 To K + 1: o.Bump: Next
    mSaid(K) = o.Text & "/"
    o.Text = "t" & K
    o.Keep VarPtr(mTold(0, K))
    o.OpenPlate "plate " & K
    t = Timer
    Do While Timer >= t And Timer < t + 0.4: DoEvents: Loop
    mSaid(K) = mSaid(K) & o.Bump & "/" & o.Counts & "/" & o.Mains & "/" & (o.MainThread = App.ThreadID) & "/" & (o.Thread = App.ThreadID) & "/" & o.PlateSays & "/" & o.Text
    If Not Leaves Then o.ClosePlate
    Exit Sub
Failed:
    mSaid(K) = "error " & Err.Number & " " & Err.Description
End Sub

' An object of the first thread, used here.
Public Function Abroad() As String
    Abroad = mCell.Bump & "/" & mCell.Mains & "/" & (mCell.MainThread = App.ThreadID)
End Function

' Wait returns when the result is there; the thread leaves the library just after that.
Private Sub Ended(ByVal K As Long)
    Dim t As Single
    t = Timer
    Do While mTold(3, K) = 0 And Timer >= t And Timer < t + 5: DoEvents: Loop
End Sub

Private Sub Apart(ByVal Project As String)
    Dim o As Object, t(0 To 4) As Thread, k As Long, i As Long, x As Thread
    Say Project
    Set o = CreateObject(Project & ".Cell")
    For i = 1 To 3: o.Bump: Next
    Check "Main", o.Bump & "/" & o.Mains & "/" & (o.MainThread = App.ThreadID) & "/" & o.Text, "4/1/True/main,two"
    o.OpenPlate "first"
    Erase mTold
    For k = 0 To 4: Set t(k) = CallNew Lane(Project, k, k = 2): Next
    For k = 0 To 4
        Do While t(k).Running: DoEvents: Loop
        t(k).Wait
        Ended k
        Check "thread " & k, mSaid(k), "main,two/" & k + 2 & "/1/1/True/True/plate " & k & ",plate " & k & ",1,1/t" & k & ",t" & k & "2"
        Check "its end " & k, (mTold(0, k) = mIds(k)) & "/" & mTold(1, k) & "/" & mTold(2, k) & "/" & mTold(3, k), "True/1/" & k + 2 & "/" & 5
        Check "its form " & k, mTold(4, k) = mIds(k), "True"
    Next
    Check "Main after them", o.Bump & "/" & o.Text & "/" & o.PlateSays, "5/main,two/first,first,1,1"
    Set mCell = o
    Set x = CallNew Abroad
    x.Wait
    Check "Main's object on a thread", x.Result, "1/1/True"
    Check "Main after that", o.Bump, "6"
    o.ClosePlate
    Set mCell = Nothing
End Sub

Public Sub Small(ByVal Project As String, ByVal K As Long)
    Dim o As Object
    Set o = CreateObject(Project & ".Cell")
    o.Keep VarPtr(mTold(0, K))
    o.OpenPlate "small"
End Sub

Private Function Handles() As Long
#If Linux Then
#Else
    Handles = GetGuiResources(GetCurrentProcess(), 0) + GetGuiResources(GetCurrentProcess(), 1)
#End If
End Function

Private Sub Many(ByVal Project As String)
    Dim t(0 To 7) As Thread, r As Long, k As Long, s As String, count As Long, first As Long
    For r = 1 To 25
        Erase mTold
        For k = 0 To 7: Set t(k) = CallNew Small(Project, k): Next
        For k = 0 To 7: t(k).Wait: Ended k: count = count + mTold(1, k): Next
        If r = 5 Then first = Handles()
        If r Mod 5 = 0 Then s = s & " " & Handles()
    Next
    Check Project & ": 200 threads ended", count, 200
    Check Project & ": handles" & s, (Handles() - first < 20), "True"
End Sub

Sub Main()
    Dim o As Object, x As Thread
    Console.Show
    If Dir$(App.Path & "/Host.txt") <> "" Then Kill App.Path & "/Host.txt"
    Apart "UbeCells"
    Apart "UbeQuiet"
    Set o = CreateObject("UbeCells.Cell")
    Check "a thread of the library", o.Work(7), "7,0,worker,1|6"
    Check "it uses the form of another", o.WorkOn, "mine+other,0"
    o.ClosePlate
    Many "UbeCells"
    Many "UbeQuiet"
    ' (not marked: all threads share its variables)
    Set mCell = CreateObject("UbeShare.Cell")
    mCell.Bump
    Set x = CallNew Abroad
    x.Wait
    Check "a library with one copy", x.Result & "/" & mCell.Bump, "2/1/False/3"
    Say mGood & " good, " & mWrong & " wrong"
End Sub
