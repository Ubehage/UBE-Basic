Attribute VB_Name = "AcrossMain"
Option Explicit
' One object of an ActiveX EXE, used by several threads of this program: whoever got it, it can be used everywhere.
Private Declare Function OpenProcess Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal h As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function OpenThread Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function CloseHandle Lib "kernel32" (ByVal h As LongPtr) As Long
Private mCount As Long, mBad As Long, mFlag As Long
Private mLate As Object, mEarly As UbeShare.Tally, mBox As Collection, mEar As Ear
Private mGate As New Mutex

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    SyncLock mGate
        mCount = mCount + 1
        If CStr(Got) <> CStr(Wanted) Then mBad = mBad + 1
        Console.WriteLine IIf(CStr(Got) = CStr(Wanted), "ok    ", "WRONG ") & What & ": " & Got & IIf(CStr(Got) = CStr(Wanted), "", ", wanted " & Wanted)
    End SyncLock
End Sub

Private Sub Failed(ByVal Where As String)
    Check Where, "error " & Hex$(Err.Number) & " " & Err.Description, "no error"
End Sub

' Everything that can be done with such an object, on a thread that did not get it. Base: what it counts now.
Private Sub UseAll(ByVal Who As String, ByVal Base As Long)
    Dim o As Object, e As UbeShare.Tally, v As Variant, n As Long, other As Object, before As Object, ear1 As Ear, t As Thread
    On Error GoTo Bad
    Check Who & ", late", mLate.Add(1), Base + 1
    Check Who & ", early", mEarly.Add(1), Base + 2
    mLate.Total = Base
    Check Who & ", Let and Get", mEarly.Total, Base
    Check Who & ", default member", mLate + 0, Base
    Check Who & ", TypeName", TypeName(mLate), "Tally"
    Check Who & ", TypeOf", TypeOf mLate Is UbeShare.Tally, True
    Set e = mLate: Set o = mEarly
    Check Who & ", in variables of its own", e.Add(1) + o.Add(1), 2 * Base + 3
    Check Who & ", Is", (e Is mLate) And (o Is mEarly) And (mLate Is mEarly), True
    mLate.Total = Base
    Set o = mLate.Fresh(50)
    Check Who & ", an object that it gives", o.Add(1), 51
    Check Who & ", Is another", o Is mLate, False
    Check Who & ", as argument, early", e.SumWith(mLate), 2 * Base
    Check Who & ", as argument, early both", mEarly.SumWith(mEarly), 2 * Base
    Check Who & ", as argument, late", o.LateSumWith(mLate), Base + 51
    Check Who & ", comes back as itself", mLate.IsMe(mLate), True
    Set other = mLate
    Set before = other
    mLate.Leave other
    Check Who & ", ByRef, left as it is", (other Is before) And (other.Total = Base + 1), True
    mLate.Replace mBox("object")
    Check Who & ", in a Collection", mBox("object").Total, Base + 1
    mLate.Replace other
    Check Who & ", ByRef, replaced", other.Total, Base + 1001
    mLate.Total = Base
    For Each v In mLate.Numbers: n = n + v: Next
    Check Who & ", For Each", n, 6
    Set ear1 = New Ear
    Set ear1.Source = mLate
    mEarly.Tell 5
    Check Who & ", its event", ear1.Heard, 5
    Set ear1.Source = Nothing
    mEarly.Tell 5
    Check Who & ", and no more", ear1.Heard, 5
    On Error Resume Next
    mLate.Refuse
    Check Who & ", its error, late", Err.Number - vbObjectError & " " & Err.Description, "77 refused by the other program"
    Err.Clear
    mEarly.Refuse
    Check Who & ", its error, early", Err.Number - vbObjectError & " " & Err.Description, "77 refused by the other program"
    Err.Clear
    n = mLate.NoSuchThing
    Check Who & ", no such member", Err.Number, 438
    Exit Sub
Bad: Failed Who
End Sub

Private Sub Make()
    Set mLate = CreateObject("UbeShare.Tally"): Set mEarly = mLate
    Set mBox = New Collection: mBox.Add mLate, "object"
End Sub

Private Sub Forget()
    Set mLate = Nothing: Set mEarly = Nothing: Set mBox = Nothing
End Sub

Private Sub Taken(ByVal O As Object, ByVal E As UbeShare.Tally, ByVal V As Variant, ByVal Inside As Variant)
    On Error GoTo Bad
    Check "argument, late", O.Add(1), 1
    Check "argument, early", E.Add(1), 2
    Check "argument, Variant", V.Add(1), 3
    Check "argument, array", Inside(1).Add(1), 4
    AtomicExchange mFlag, 1
    Exit Sub
Bad: Failed "argument": AtomicExchange mFlag, 1
End Sub

Private Sub Alone(ByVal O As Object, ByVal E As UbeShare.Tally)
    Dim n As Long
    On Error GoTo Bad
    n = O.Add(1) + E.Add(1)
    AtomicExchange mFlag, n
    Exit Sub
Bad: AtomicExchange mFlag, -Err.Number
End Sub

Private Sub Many(ByVal Times As Long)
    Dim i As Long
    On Error GoTo Bad
    For i = 1 To Times: mLate.Add 1: mEarly.Add 1: Next i
    Exit Sub
Bad: Failed "many threads"
End Sub

Private Sub Speed(ByVal Who As String)
    Dim t As Double, i As Long, o As Object
    On Error GoTo Bad
    t = Timer
    For i = 1 To 500: mLate.Add 0: Next i
    Console.WriteLine "      " & Who & ": " & Format$((Timer - t) * 2000, "0.0") & " microseconds for a call through the shared variable"
    Set o = mLate: t = Timer
    For i = 1 To 500: o.Add 0: Next i
    Console.WriteLine "      " & Who & ": " & Format$((Timer - t) * 2000, "0.0") & " through a variable of its own"
    Exit Sub
Bad: Failed "speed"
End Sub

Public Sub AcrossAll()
    Dim t As Thread, j(1 To 6) As Thread, i As Long, h As LongPtr, began As Double, v(1 To 1) As Variant
    Make
    mLate.Total = 100
    h = OpenThread(&H100000, 0, mLate.Process)
    Set t = CallNew UseAll("made by Main", 100): t.Wait
    mLate.Total = 0: Set v(1) = mLate
    Set t = CallNew Taken(mLate, mEarly, mLate, v): t.Wait
    Set v(1) = Nothing
    ' Main neither waits nor takes messages: what was handed over can be used all the same
    mLate.Total = 0: mFlag = 0: began = Timer
    Set t = CallNew Alone(mLate, mEarly)
    Do While AtomicAdd(mFlag, 0) = 0 And Timer - began < 5: Loop
    Check "argument, while Main computes", AtomicAdd(mFlag, 0), 3
    t.Wait
    mLate.Total = 0
    For i = 1 To 6: Set j(i) = CallNew Many(50): Next i
    For i = 1 To 6: j(i).Wait: Next i
    Check "many threads", mLate.Total, 600
    Speed "Main"
    Set t = CallNew Speed("another thread"): t.Wait
    Set t = CallNew Forget(): t.Wait
    Check "let go by another thread, the program ends", WaitForSingleObject(h, 3000), 0
    CloseHandle h
    Set t = CallNew Make(): t.Wait
    mLate.Total = 200
    h = OpenThread(&H100000, 0, mLate.Process)
    UseAll "made by a thread that has ended", 200
    Set t = CallNew UseAll("the same, a third thread", 200): t.Wait
    Forget
    Check "let go by Main, the program ends", WaitForSingleObject(h, 3000), 0
    CloseHandle h
End Sub
Public Sub Totals()
    Console.WriteLine mCount - mBad & " good, " & mBad & " wrong"
End Sub

' (for World.frm)
Public Sub MakeHere()
    Make
    mLate.Total = 300
    AtomicExchange mFlag, 77
End Sub

Public Function IsMade() As Boolean
    IsMade = (AtomicAdd(mFlag, 0) = 77)
End Function

Public Sub UseMade(ByVal Who As String, ByVal Base As Long)
    UseAll Who, Base
End Sub

Public Sub LetGo()
    Forget
End Sub
