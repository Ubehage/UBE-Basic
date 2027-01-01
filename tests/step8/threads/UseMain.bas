Attribute VB_Name = "UseMain"
Option Explicit
' Objects of an ActiveX EXE on threads of their own (UbeLanes: ThreadPerObject), on three in turn (UbePool: MaxNumberOfThreads=3) and on one (UbeOne).
Private Declare Function OpenProcess Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function OpenThread Lib "kernel32" (ByVal Access As Long, ByVal Inherit As Long, ByVal Id As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal h As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal h As LongPtr) As Long
Private mCount As Long, mBad As Long
Private mYielded As Long
Private mModal As Long, mTold As Long
Private mGate As New Mutex, mFailed As Long, mFirst As String, mIds(1 To 2000) As Long, mServers(1 To 2000) As LongPtr, mSeen As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    mCount = mCount + 1
    If CStr(Got) <> CStr(Wanted) Then mBad = mBad + 1
    Console.WriteLine IIf(CStr(Got) = CStr(Wanted), "ok    ", "WRONG ") & What & ": " & Got & IIf(CStr(Got) = CStr(Wanted), "", ", wanted " & Wanted)
End Sub

Private Function ThreadEnds(ByVal h As LongPtr, ByVal Milliseconds As Long) As Boolean
    ThreadEnds = (WaitForSingleObject(h, Milliseconds) = 0)
End Function

Private Function TextOf(ByVal File As String) As String
    Dim f As Long, s As String
    If Dir$(File) = "" Then Exit Function
    f = FreeFile
    Open File For Input As #f
    Do Until EOF(f)
        Line Input #f, s
        TextOf = TextOf & s & ";"
    Loop
    Close #f
End Function

Public Sub WorkFor(ByVal Server As String, ByVal Milliseconds As Long)
    Dim o As Object, x As Double
    Set o = CreateObject(Server & ".Lane")
    x = o.Work(Milliseconds)
End Sub

Public Sub YieldOn(ByVal Server As String, ByVal Milliseconds As Long)
    Dim o As Object
    Set o = CreateObject(Server & ".Lane")
    mYielded = o.Yield(Milliseconds)
End Sub

' A modal form on a thread of its own in the server, closed after so many milliseconds.
Public Sub ModalOn(ByVal Milliseconds As Long)
    Dim o As Object, n As Long
    On Error Resume Next
    Set o = CreateObject("UbeLanes.Lane")
    n = o.ModalPlate(Milliseconds)
    If Err.Number <> 0 Then n = Err.Number
    If n <> 0 Then mTold = AtomicExchange(mModal, n)
End Sub

' Two modal forms at a time while a third thread has one too: each stops only its own thread, and nothing of them is left.
Private Sub Plates()
    Dim o As Object, t(1 To 2) As Thread, i As Long, k As Long, gdi As Long, windows As Long, lost As Long, s As String
    Set o = CreateObject("UbeLanes.Lane")
    Check "a third form", o.LoadPlate(True), 0
    For i = 1 To 61
        For k = 1 To 2: Set t(k) = CallNew ModalOn(10 * k + i Mod 7): Next
        On Error Resume Next
        If o.Mains <> 1 Then lost = lost + 1
        If Err.Number <> 0 Then lost = lost + 1000
        On Error GoTo 0
        For k = 1 To 2: t(k).Wait: Next
        Sleep IIf(i Mod 20 = 1, 300, 20)
        If i Mod 20 = 1 Then s = s & "  " & 2 * i & ": " & o.Handles(0) & " " & o.Handles(1)
        If i = 21 Then gdi = o.Handles(0): windows = o.Handles(1)
    Next
    Console.WriteLine "threads, handles of GDI and of windows:" & s
    Check "modal forms, 122 on as many threads", mModal, 0
    Check "the third thread goes on meanwhile", lost, 0
    For i = 1 To 30
        If o.Handles(0) <= gdi + 2 And o.Handles(1) <= windows + 2 Then Exit For
        Sleep 100
    Next
    ' (Windows keeps one or two for itself now and then; what the last 80 threads leave would be 80 or more)
    Check "handles of GDI that they left", Abs(o.Handles(0) - gdi) <= 2, True
    Check "and of windows", Abs(o.Handles(1) - windows) <= 2, True
    Check "it unloads its own", o.LoadPlate(False), 0
End Sub

' Nobody holds an object any more, but a thread has a form: the server lives until that is closed.
Private Sub FormAlone()
    Dim o As Object, p As LongPtr
    Set o = CreateObject("UbeLanes.Lane")
    p = OpenProcess(&H100000, 0, o.Process)
    Check "a form of the last object", o.LoadPlate(True), 0
    o.ClosePlate 1500
    Set o = Nothing
    Check "keeps the server alive", ThreadEnds(p, 800), False
    Check "until it is closed", ThreadEnds(p, 5000), True
    CloseHandle p
End Sub

' The last object goes and the next is wanted at once: the server that is about to end answers, or a new one does.
Private Sub Churn(ByVal Server As String, ByVal WithForm As Boolean)
    Dim o As Object, i As Long, bad As Long, first As String, n As Long
    On Error Resume Next
    For i = 1 To 200
        Err.Clear
        Set o = Nothing
        Set o = CreateObject(Server & ".Lane")
        If WithForm Then n = o.LoadPlate(True): n = o.LoadPlate(False)
        If o.Mains <> 1 Or Err.Number <> 0 Then bad = bad + 1: If first = "" Then first = i & ": " & Err.Number & " " & Err.Description
    Next
    Set o = Nothing
    On Error GoTo 0
    If first <> "" Then Console.WriteLine first
    Check "one object after the other, " & Server & IIf(WithForm, ", with a form", ""), bad, 0
End Sub

' One of a crowd: gets an object, uses it and lets it go, with pauses, so that the server often ends just while another asks for one.
Public Sub OneOfMany(ByVal Server As String, ByVal Who As Long)
    Dim o As Object, i As Long, k As Long, id As Long, n As Long, s As String, at As String
    Rnd -Who
    For i = 1 To 100
        On Error Resume Next
        Err.Clear
        at = "New": id = 0
        Set o = CreateObject(Server & ".Lane")
        If Err.Number = 0 Then at = "use": n = o.Mains: id = o.Process
        s = ""
        If Err.Number <> 0 Then s = Who & "." & i & ", " & at & ": " & Hex$(Err.Number) & " " & Err.Description
        On Error GoTo 0
        SyncLock mGate
            If s <> "" Then mFailed = mFailed + 1: If mFirst = "" Then mFirst = s
            For k = 1 To mSeen
                If mIds(k) = id Then Exit For
            Next
            If k > mSeen And id <> 0 Then mSeen = k: mIds(k) = id: mServers(k) = OpenProcess(&H100000, 0, id)
        End SyncLock
        Set o = Nothing
        Sleep Rnd * 60
    Next
End Sub

' Six threads at it at once: no call may fail, and no server stays behind.
Private Sub Crowd(ByVal Server As String)
    Dim t(1 To 6) As Thread, i As Long, left_ As Long
    mFailed = 0: mFirst = "": mSeen = 0
    For i = 1 To 6: Set t(i) = CallNew OneOfMany(Server, i): Next
    For i = 1 To 6: t(i).Wait: Next
    If mFirst <> "" Then Console.WriteLine mFirst
    Check "six threads, 600 objects, " & Server, mFailed, 0
    For i = 1 To mSeen
        If mServers(i) <> 0 Then
            If Not ThreadEnds(mServers(i), 5000) Then left_ = left_ + 1
            CloseHandle mServers(i)
        End If
    Next
    Check "servers that stay behind, " & Server, left_, 0
    Console.WriteLine "      (it was started " & mSeen & " times)"
End Sub

' How long four objects take that work for half a second each, asked for by four threads.
Private Function Four(ByVal Server As String) As Double
    Dim t(1 To 4) As Thread, i As Long, s As Double, warm As Object
    Set warm = CreateObject(Server & ".Lane")
    s = Timer
    For i = 1 To 4: Set t(i) = CallNew WorkFor(Server, 500): Next
    For i = 1 To 4: t(i).Wait: Next
    Four = Timer - s
End Function

' One client's object works and lets calls in: another's object of the same thread is called meanwhile. (Every Threads-th is on that one.)
Private Sub Yields(ByVal Server As String, ByVal Threads As Long)
    Dim o As Object, t As Thread, s As Double, more(1 To 3) As Object, i As Long
    Set o = CreateObject(Server & ".Lane")
    For i = 2 To Threads: Set more(i) = CreateObject(Server & ".Lane"): Next
    Set t = CallNew YieldOn(Server, 1000)
    s = Timer: Do While Timer - s < 0.3: Loop
    o.Poke: o.Poke: o.Poke
    t.Wait
    Check Server & ": DoEvents lets calls in", mYielded, 3
End Sub

Private Function Problem(ByVal Class As String) As String
    Dim o As Object
    On Error Resume Next
    Set o = CreateObject(Class)
    Problem = Err.Number & " " & Err.Description
End Function

Private Sub PerObject()
    Dim a As UbeLanes.Lane, b As UbeLanes.Lane, c As UbeLanes.Lane, h As LongPtr, p As LongPtr, e As New Listener, id As Long, i As Long, s As Double
    Set a = New UbeLanes.Lane: Set b = New UbeLanes.Lane
    p = OpenProcess(&H100000, 0, a.Process)
    Check "one process", a.Process = b.Process, True
    Check "each on its own thread", a.Thread = b.Thread, False
    Check "Main has run once on each", a.Mains & " " & b.Mains & " " & (a.MainThread = a.Thread) & " " & (b.MainThread = b.Thread), "1 1 True True"
    Check "StartMode", a.StartMode & b.StartMode, "11"
    a.SetShared "A", 5
    Check "a's variables", a.Shared, "A/A2/Ak/5/1/6"
    Check "b's variables", b.Shared, "main/two//0/1/0"
    Check "a Static of a's thread", a.Shared, "A/A2/Ak/5/2/6"
    Check "Class_Initialize counted", a.Lanes & b.Lanes, "11"
    Set c = a.Sibling
    Check "New stays on the thread", c.Thread = a.Thread, True
    Check "and shares its variables", c.Shared & " " & a.Lanes, "A/A2/Ak/5/3/6 2"
    h = OpenThread(&H100000, 0, a.Thread)
    a.Keep "kept"
    Set a = Nothing
    Check "the thread lives on for the other object", ThreadEnds(h, 500), False
    Set c = Nothing
    Check "and ends with it", ThreadEnds(h, 3000), True
    CloseHandle h
    Check "its last object could still read them", TextOf(App.Path & "\Lanes.txt"), "kept ends, A A2;"
    Set c = b.Outsider("UbeLanes")
    Check "CreateObject gives another thread", c.Thread = b.Thread, False
    Check "with variables of its own", c.Shared, "main/two//0/1/0"
    id = b.OutsiderThread("UbeLanes")
    Check "an own class holds it", id <> -1 And id <> b.Thread And id <> c.Thread, True
    Set e.Source = b
    b.WorkLater 50
    Check "events", e.Heard, "0 1 "
    Set e.Source = Nothing
    On Error Resume Next
    b.Fail 1111, "said so"
    Check "an error", Err.Number & " " & Err.Description, "1111 said so"
    On Error GoTo 0
    Check "a form on such a thread", b.LoadPlate(True), 0
    Set a = New UbeLanes.Lane
    Check "and one on another thread at the same time", a.LoadPlate(True), 0
    Check "the first unloads its own", b.LoadPlate(False), 0
    h = OpenThread(&H100000, 0, a.Thread)
    a.ClosePlate 700
    Set a = Nothing
    Check "a form keeps its thread", ThreadEnds(h, 300), False
    Check "until it is unloaded", ThreadEnds(h, 3000), True
    CloseHandle h
    Plates
    Check "an object that fails", Left$(Problem("UbeLanes.Bad"), 4), "1234"
    Check "a class that is none", Left$(Problem("UbeLanes.Only"), 3), "429"
    s = Timer
    For i = 1 To 200
        Set a = New UbeLanes.Lane
        If a.Mains <> 1 Then mBad = mBad + 1
    Next
    Console.WriteLine "      200 objects, each on a new thread: " & Format$(Timer - s, "0.00") & " s"
    Set a = Nothing: Set b = Nothing: Set c = Nothing: Set e = Nothing
    Check "the process ends", ThreadEnds(p, 5000), True
    CloseHandle p
    FormAlone
End Sub

Private Sub Pool()
    Dim o(1 To 7) As Object, i As Long, s As String, p As LongPtr, x As Object
    For i = 1 To 7: Set o(i) = CreateObject("UbePool.Lane"): Next
    p = OpenProcess(&H100000, 0, o(1).Process)
    For i = 1 To 7: s = s & IIf(o(i).Thread = o(1).Thread, "1", IIf(o(i).Thread = o(2).Thread, "2", IIf(o(i).Thread = o(3).Thread, "3", "?"))): Next
    Check "three threads in turn", s, "1231231"
    Check "Main once on each", o(1).Mains & o(2).Mains & o(3).Mains & o(4).Mains, "1111"
    o(1).SetShared "P", 1
    Check "those of one thread share", o(4).Shared, "P/P2/Pk/1/1/2"
    Check "the others do not", o(2).Shared, "main/two//0/1/0"
    s = ""
    For i = 1 To 3: s = s & (o(3).OutsiderThread("UbePool") = o(3).Thread) & " ": Next
    Check "CreateObject takes turns too", Len(s) - Len(Replace(s, "T", "")), 1
    Set x = o(2).Outsider("UbePool")
    Check "and gives the object", x.Mains, 1
    Set x = Nothing
    o(2).Keep "pooled"
    For i = 1 To 7: Set o(i) = Nothing: Next
    Check "the process ends", ThreadEnds(p, 5000), True
    Check "its threads ended in order", TextOf(App.Path & "\Lanes.txt"), "pooled ends, main two;"
    CloseHandle p
End Sub

Sub Main()
    Dim t As Double, o As Object, q As Object
    Console.Show
    On Error Resume Next
    Kill App.Path & "\Lanes.txt"
    On Error GoTo 0
    If Trim$(Command$) = "plates" Then
        ' (only the forms)
        Plates
        FormAlone
        Console.WriteLine mCount & " checks, " & mBad & " wrong"
        Exit Sub
    End If
    If Trim$(Command$) = "churn" Then
        Churn "UbeLanes", False: Churn "UbeLanes", True
        Churn "UbePool", False: Churn "UbePool", True
        Churn "UbeOne", False: Churn "UbeOne", True
        Crowd "UbeLanes": Crowd "UbePool": Crowd "UbeOne"
        Console.WriteLine mCount & " checks, " & mBad & " wrong"
        Exit Sub
    End If
    PerObject
    Kill App.Path & "\Lanes.txt"
    Pool
    Set o = CreateObject("UbeOne.Lane"): Set q = CreateObject("UbeOne.Lane")
    Check "UbeOne: all on one thread", (o.Thread = q.Thread) & o.Mains & q.Lanes, "True12"
    Set o = Nothing: Set q = Nothing
    Yields "UbePool", 3: Yields "UbeOne", 1
    t = Four("UbeLanes"): Check "UbeLanes: four at once (" & Format$(t, "0.00") & " s)", t < 1.2, True
    t = Four("UbePool"): Check "UbePool: four on three (" & Format$(t, "0.00") & " s)", t > 0.9 And t < 1.7, True
    t = Four("UbeOne"): Check "UbeOne: one after the other (" & Format$(t, "0.00") & " s)", t >= 1.9, True
    Console.WriteLine mCount & " checks, " & mBad & " wrong"
End Sub
