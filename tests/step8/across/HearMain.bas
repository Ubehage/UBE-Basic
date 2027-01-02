Attribute VB_Name = "HearMain"
Option Explicit
' An object of another program calls back into the thread that waits for it: events, arguments, nested calls. A thread of CallNew with a form must hear them as
' Main does. Hear [ROUNDS]; the list of cases is in Sub OneRound. Who waits longer than TOO_LONG hangs: then the program says so and ends with code 3.
Private Declare Function FindWindowW Lib "user32" (ByVal Class As LongPtr, ByVal Title As LongPtr) As LongPtr
Private Declare Function PostMessageW Lib "user32" (ByVal h As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Private Const TOO_LONG As Long = 15000
Private mCount As Long, mBad As Long, mAt As String, mSteps As Long
Private mGate As New Mutex
Private mShared As UbeHear.Caller, mLate As Object, mForms(1 To 2) As Listener, mReady As Long, mFree As Long
Private Type Place
    O As UbeHear.Caller
    V As Variant
End Type
Private mNew As New UbeHear.Caller, mList() As UbeHear.Caller, mAny As Variant, mPlace As Place, mBag As New Collection, mHolder As New Holder, mMade As UbeHear.Caller
Private mSlots As Variant, mWords As Object

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    SyncLock mGate
        mCount = mCount + 1
        mAt = What
        mSteps = mSteps + 1
        If CStr(Got) <> CStr(Wanted) Then mBad = mBad + 1: Console.WriteLine "WRONG " & What & ": " & Got & ", wanted " & Wanted
    End SyncLock
End Sub

Private Sub Failed(ByVal Where As String)
    Check Where, "error " & Hex$(Err.Number) & " " & Err.Description, "no error"
End Sub

' Ends the program when nothing goes on any more.
Private Sub Guard()
    Dim seen As Long, since As Double
    Do
        since = Timer
        seen = AtomicAdd(mSteps, 0)
        Do While AtomicAdd(mSteps, 0) = seen
            Sleep 50
            If Timer - since > TOO_LONG / 1000 Then
                Console.WriteLine "HANGS after: " & mAt
                Sleep 2000
                App.ExitCode = 3
                End
            End If
        Loop
    Loop
End Sub

' Presses OK in the box called Title.
Private Sub Press(ByVal Title As String)
    Dim h As LongPtr, i As Long, k As Long
    For i = 1 To 500
        h = FindWindowW(StrPtr("#32770"), StrPtr(Title))
        If h <> 0 Then k = PostMessageW(h, 16, 0, 0): Exit Sub             ' WM_CLOSE: a box with OK alone gives that
        Sleep 10
    Next
End Sub

' Events of the object in a form, a UserControl and classes of this thread. First: "object" or "form".
Private Sub Events(ByVal Who As String, ByVal First As String)
    Dim o As UbeHear.Caller, f As Listener, h As Hearer, early As Hearer, name As String
    On Error GoTo Bad
    name = Who & ", first the " & First
    If First = "form" Then
        Set f = New Listener: f.Show
        Set o = New UbeHear.Caller
    Else
        Set o = New UbeHear.Caller
        Set early = New Hearer: Set early.O = o
        Check name & ": a class before the form", o.Ask(3), 6
        Set f = New Listener
        Set early.F = f: f.Show
        Check name & ": the same class, it uses the form now", o.Ask(4), 10
        Check name & ": the form shows it", f.Label1.Caption, 4
        Set early.O = Nothing: Set early = Nothing
    End If
    f.Caption = name
    Set f.O = o
    Check name & ": form", o.Ask(20), 210
    Check name & ": form, heard", f.Heard & " " & f.Label1.Caption & " " & f.Elsewhere, "20 20 0"
    f.Does = "nested"
    Check name & ": a call back into the object", o.Ask(5), 15
    f.Does = "modal"
    Check name & ": a modal form in the event", o.Ask(2), 3
    f.Does = "box"
    CallNew Press(name)
    Check name & ": a box in the event", o.Ask(1), 1
    f.Does = ""
    Set f.O = Nothing
    Check name & ": nobody hears", o.Ask(1), 0
    Set f.Ring1.O = o
    Check name & ": UserControl", o.Ask(20), 210
    Check name & ": UserControl, heard", f.Ring1.Heard, 20
    Set f.Ring1.O = Nothing
    Set h = New Hearer
    Set h.F = f: Set h.O = o
    Check name & ": class", o.Ask(20), 210
    Check name & ": class, heard", h.Heard & " " & f.Label1.Caption, "20 20"
    Set h.O = Nothing
    Check name & ": the form as an argument", o.CallBack(f, 10), 55
    Check name & ": the class as an argument", o.CallBack(h, 10), 55
    Check name & ": the UserControl as an argument", o.CallBack(f.Ring1.Object, 10), 55
    ' (first the object: it is older than the thread's first form)
    Check name & ": the object as its own argument", o.Same(o) & " " & o.Same(o.Fresh()), "True False"
    Check name & ": nothing lost", f.Heard & " " & h.Heard & " " & f.Ring1.Heard, "38 30 30"
    Set h = Nothing
    Unload f
    Exit Sub
Bad: Failed name
End Sub

' Two threads with a form each, at the same time with an object of their own; then each has the other one's object call too.
Private Sub Pair(ByVal K As Long)
    Dim o As UbeHear.Caller, i As Long
    On Error GoTo Bad
    Set o = New UbeHear.Caller
    Set mForms(K) = New Listener
    mForms(K).Caption = "pair " & K: mForms(K).Move 600 + 4200 * (K - 1), 3000: mForms(K).Show
    Set mForms(K).O = o
    AtomicAdd mReady, 1
    Do While AtomicAdd(mReady, 0) < 2: DoEvents: Loop
    For i = 1 To 10
        Check "pair: own object", o.Ask(10), 55
        ' (this writes on the other one's form while that one waits for its object)
        mForms(3 - K).Ring1.Told i
    Next
    AtomicAdd mReady, 1
    Do While AtomicAdd(mReady, 0) < 4: DoEvents: Loop
    Set mForms(K).O = Nothing
    Unload mForms(K)
    Exit Sub
Bad: Failed "pair"
End Sub

' One object, heard by the forms of two threads: one of them has it called, the other one waits for messages.
Private Sub Hears(ByVal K As Long)
    On Error GoTo Bad
    Set mForms(K) = New Listener
    mForms(K).Caption = "both hear " & K: mForms(K).Move 600 + 4200 * (K - 1), 5400: mForms(K).Show
    Set mForms(K).O = mShared
    AtomicAdd mReady, 1
    Do While AtomicAdd(mReady, 0) < 2: DoEvents: Loop
    If K = 1 Then
        Check "one object, two forms", mShared.Ask(10) > 0, True
        AtomicAdd mReady, 1
    End If
    Do While AtomicAdd(mReady, 0) < 3: DoEvents: Loop
    Check "one object, two forms: heard", mForms(K).Heard & " " & mForms(K).Elsewhere, "10 0"
    Set mForms(K).O = Nothing
    Unload mForms(K)
    Exit Sub
Bad: Failed "one object, two forms"
End Sub

' A thread with a form stores an object that others use, also while it computes and after its end. Free: it made the object before it loaded the form.
Private Sub Gives(ByVal Early As Boolean, ByVal Free As Boolean)
    Dim f As Listener, began As Double
    On Error GoTo Bad
    If Not Free Then Set f = New Listener: f.Show
    If Early Then Set mShared = New UbeHear.Caller: Set mLate = mShared Else Set mLate = CreateObject("UbeHear.Caller"): Set mShared = mLate
    If Free Then Set f = New Listener: f.Show
    Check "its own object, late", mLate.Add(1), 1
    Check "its own object, early", mShared.Add(1), 2
    Check "its own object, Is", (mLate Is mShared) And TypeOf mLate Is UbeHear.Caller, True
    AtomicExchange mFree, 0
    AtomicExchange mReady, 1
    began = Timer
    Do While Timer - began < 1.5: Loop
    AtomicExchange mFree, 1
    Do While AtomicAdd(mReady, 0) < 2: DoEvents: Loop
    Unload f
    Exit Sub
Bad: Failed "gives": AtomicExchange mReady, 1
End Sub

Private Sub Given(ByVal Early As Boolean, ByVal Free As Boolean)
    Dim t As Thread, name As String, n As Long
    On Error GoTo Bad
    name = IIf(Free, "made before the form", "made after the form") & IIf(Early, ", early: ", ", late: ")
    mReady = 0
    Set t = CallNew Gives(Early, Free)
    Do While AtomicAdd(mReady, 0) = 0: DoEvents: Loop
    Check name & "used while its thread computes", mShared.Add(1), 3
    Check name & "the thread still computes", AtomicAdd(mFree, 0) = 0, True
    Check name & "used again", mLate.Add(1), 4
    AtomicExchange mReady, 2
    t.Wait
    On Error Resume Next
    n = mShared.Add(1)
    Check name & "used after the end of its thread", IIf(Err.Number = 0, n, "an error"), 5
    Err.Clear
    n = 0
    n = mLate.Add(1)
    Check name & "used after that, late", IIf(Err.Number = 0, n, "an error"), 6
    Set mShared = Nothing: Set mLate = Nothing
    Exit Sub
Bad: Failed "given": AtomicExchange mReady, 2
End Sub

' Every place where others can get at an object.
Private Sub Fills()
    Dim f As Listener, o As UbeHear.Caller, began As Double
    On Error GoTo Bad
    Set f = New Listener: f.Show
    Set o = New UbeHear.Caller
    Set f.O = o                                                             ' (the events go on coming to this thread)
    ReDim mList(1 To 2)
    Set mList(2) = New UbeHear.Caller
    Set mAny = New UbeHear.Caller
    Set mPlace.O = New UbeHear.Caller
    Set mPlace.V = o.Fresh()
    mBag.Add New UbeHear.Caller
    mBag.Add CreateObject("UbeHear.Caller"), "late"
    Set mHolder.O = New UbeHear.Caller
    Set mHolder.V = o.Fresh()
    mSlots = Array(New UbeHear.Caller, o.Fresh())
    Set mWords = CreateObject("Scripting.Dictionary")
    Set mWords.Item("set") = o.Fresh()
    mWords.Add "added", o.Fresh()
    Set mSlots(0) = o.Fresh(): mWords.Add "variant", mSlots(0)
    Check "places: a dictionary gives the same", mWords("variant") Is mSlots(0), True
    Through mMade
    mNew.Add 0
    mHolder.Made.Add 0
    Check "places: the thread's own, heard", o.Ask(10) & " " & f.Heard & " " & f.Elsewhere, "55 10 0"
    Set f.O = Nothing
    AtomicExchange mFree, 0
    AtomicExchange mReady, 1
    began = Timer
    Do While Timer - began < 1.5: Loop
    AtomicExchange mFree, 1
    Do While AtomicAdd(mReady, 0) < 2: DoEvents: Loop
    Unload f
    Exit Sub
Bad: Failed "places": AtomicExchange mReady, 1
End Sub

Private Sub Through(ByRef Where As UbeHear.Caller)
    Set Where = New UbeHear.Caller
End Sub

Private Sub Uses(ByVal Name As String, ByVal Wanted As Long)
    Dim i As Long, got As Variant
    On Error Resume Next
    For i = 1 To 14
        got = Empty
        Select Case i
        Case 1: got = mList(2).Add(1)
        Case 2: got = mAny.Add(1)
        Case 3: got = mPlace.O.Add(1)
        Case 4: got = mPlace.V.Add(1)
        Case 5: got = mBag(1).Add(1)
        Case 6: got = mBag("late").Add(1)
        Case 7: got = mHolder.O.Add(1)
        Case 8: got = mHolder.V.Add(1)
        Case 9: got = mSlots(0).Add(1)
        Case 10: got = mSlots(1).Add(1)
        Case 11: got = mNew.Add(1)
        Case 12: got = mHolder.Made.Add(1)
        Case 13: got = mWords("set").Add(1)
        Case 14: got = mWords.Item("added").Add(1)
        End Select
        If Err.Number <> 0 Then got = "error " & Hex$(Err.Number): Err.Clear
        Check "place " & i & ", " & Name, got, Wanted
    Next
    got = mMade.Add(1)
    If Err.Number <> 0 Then got = "error " & Hex$(Err.Number): Err.Clear
    Check "place 15, " & Name, got, Wanted
End Sub

Private Sub Places()
    Dim t As Thread
    On Error GoTo Bad
    mReady = 0
    Set t = CallNew Fills()
    Do While AtomicAdd(mReady, 0) = 0: DoEvents: Loop
    Uses "while the thread computes", 1
    Check "places: the thread still computes", AtomicAdd(mFree, 0) = 0, True
    AtomicExchange mReady, 2
    t.Wait
    Uses "after the end of the thread", 2
    Erase mList
    mAny = Empty: mSlots = Empty: Set mPlace.O = Nothing: mPlace.V = Empty: Set mBag = Nothing: Set mWords = Nothing: Set mHolder = Nothing: Set mMade = Nothing: Set mNew = Nothing
    Exit Sub
Bad: Failed "places": AtomicExchange mReady, 2
End Sub

' The result of a thread that had a form.
Private Function Made(ByVal Free As Boolean) As Object
    Dim f As Listener
    If Not Free Then Set f = New Listener: f.Show
    Set Made = New UbeHear.Caller
    If Free Then Set f = New Listener: f.Show
    Made.Add 5
    Unload f
End Function

Private Function ResultOf(ByVal Free As Boolean) As String
    Dim a As Thread, o As Object
    Set a = CallNew Made(Free)
    RunIt a
    On Error Resume Next
    Set o = a.Result
    ResultOf = o.Add(1)
    If Err.Number <> 0 Then ResultOf = "an error"
End Function

Private Sub Speed(ByVal WithForm As Boolean)
    Dim f As Listener, o As UbeHear.Caller, i As Long, t As Double
    If WithForm Then Set f = New Listener: f.Show
    Set o = New UbeHear.Caller
    t = Timer
    For i = 1 To 2000: o.Add 1: Next
    Console.WriteLine "      a call from a thread " & IIf(WithForm, "with", "without") & " a form: " & Format$((Timer - t) * 500, "0") & " microseconds"
    If WithForm Then Unload f
End Sub

' What a call gives to a thread with a form, used by another one while the thread computes and after its end.
Private Sub GivesBack()
    Dim f As Listener, o As UbeHear.Caller, t As Double
    Set f = New Listener: f.Show
    Set o = New UbeHear.Caller
    Set mShared = o.Fresh()
    AtomicExchange mReady, 1
    t = Timer
    Do While Timer - t < 2: Loop
    Unload f
End Sub

Private Sub Back()
    Dim t As Thread, began As Double, n As Long
    mReady = 0
    Set t = CallNew GivesBack()
    Do While AtomicAdd(mReady, 0) = 0: DoEvents: Loop
    began = Timer
    On Error Resume Next
    n = mShared.Add(1)
    Check "given by a call, while its thread computes", n & " " & Hex$(Err.Number) & " " & (Timer - began < 1), "1 0 True"
    Err.Clear
    t.Wait
    n = mShared.Add(1)
    Check "given by a call, after the end of its thread", n & " " & Hex$(Err.Number), "2 0"
    Set mShared = Nothing
End Sub

Private Sub RunIt(ByVal T As Thread)
    On Error GoTo Bad
    Do While T.Running: DoEvents: Loop
    T.Wait
    Exit Sub
Bad: Failed "a thread"
End Sub

Private Sub AllGiven()
    Dim i As Long
    For i = 0 To 3
        Given i Mod 2 = 0, i >= 2
    Next
    Check "the result of a thread, made before the form", ResultOf(True), "6"
    Check "the result of a thread, made after the form", ResultOf(False), "6"
    Places
    Back
End Sub

Private Sub OneRound()
    Dim a As Thread, b As Thread
    On Error GoTo Bad
    RunIt CallNew Events("thread", "object")
    RunIt CallNew Events("thread", "form")
    Set a = CallNew Events("thread A", "object"): Set b = CallNew Events("thread B", "form")
    RunIt a: RunIt b
    Events "Main", "object"
    Events "Main", "form"
    mReady = 0
    Set a = CallNew Pair(1): Set b = CallNew Pair(2)
    a.Wait: b.Wait
    mReady = 0: Set mShared = New UbeHear.Caller
    Set a = CallNew Hears(1): Set b = CallNew Hears(2)
    RunIt a: RunIt b
    Set mShared = Nothing
    AllGiven
    Exit Sub
Bad: Failed "round"
End Sub

Sub Main()
    Dim i As Long, n As Long
    Console.Show
    n = Val(Command$): If n = 0 Then n = 1
    CallNew Guard
    If Trim$(Command$) = "speed" Then
        For i = 1 To 5: RunIt CallNew Speed(False): RunIt CallNew Speed(True): Next
        End
    End If
    If Trim$(Command$) = "given" Then AllGiven: Totals: End
    For i = 1 To n
        mAt = "round " & i
        OneRound
    Next
    RunIt CallNew Speed(False)
    RunIt CallNew Speed(True)
    Totals
    End
End Sub

Private Sub Totals()
    Console.WriteLine mCount - mBad & " good, " & mBad & " wrong"
    App.ExitCode = IIf(mBad = 0, 0, 1)
End Sub
