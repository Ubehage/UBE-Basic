Attribute VB_Name = "MHomes"
' In a project with ThreadPerObject each thread has its own module variables, so also its own forms: FHomes is another form on each thread, and its
' events see the variables of that thread. Results in Homes.txt: "wrong 0".
Option Explicit
#If Win64 And Not Linux Then
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function GetGuiResources Lib "user32" (ByVal hProcess As LongPtr, ByVal uiFlags As Long) As Long
#End If
Public gThread As Long, gLoads As Long, gChanges As Long, gTicks As Long, gUntil As Long, gText As String
Public gKeep As FHomes


Sub Main()
    Dim wrong As Long, t(1 To 6) As Thread, i As Long, turn As Long, had As Long, lane As HomeLane
    gThread = App.ThreadID
    ' forms of threads, while Main has none and waits
    For i = 1 To 6: Set t(i) = CallNew One(i, 25): Next
    For i = 1 To 6: t(i).Wait: wrong = wrong + t(i).Result: Next
    Say "six threads: wrong " & wrong
    ' while Main has one too, and computes for a while
    FHomes.Text1.Text = "main": FHomes.Show
    For i = 1 To 6: Set t(i) = CallNew One(i, 40): Next
    Busy 500
    For i = 1 To 6: t(i).Wait: wrong = wrong + t(i).Result: Next
    If FHomes.Text1.Text <> "main" Or gChanges <> 1 Or gLoads <> 1 Or Forms.Count <> 1 Then wrong = wrong + 1
    Say "with a form of Main: wrong " & wrong
    ' modal forms on two threads: each stops its own thread only
    For i = 1 To 2: Set t(i) = CallNew Modal(i * 20): Next
    For i = 1 To 2: t(i).Wait: wrong = wrong + t(i).Result: Next
    Say "modal: wrong " & wrong
    ' many threads, one after the other
    Set t(1) = CallNew One(1, 1): t(1).Wait
    had = Handles()
    For turn = 1 To 60
        Set t(1) = CallNew One(turn, 1): t(1).Wait: wrong = wrong + t(1).Result
    Next
    Say "sixty more: wrong " & wrong & ", handles more " & (Handles() - had)
    ' a worker uses Main's form, while Main waits and while it is in DoEvents: the events run here
    gChanges = 0
    Set t(1) = CallNew Guest(FHomes, 200): t(1).Wait: wrong = wrong + t(1).Result
    Set t(1) = CallNew Guest(FHomes, 200)
    Do While t(1).Running: DoEvents: Loop
    wrong = wrong + t(1).Result
    If gChanges <> 400 Then wrong = wrong + 1: Say "changes " & gChanges
    Say "guests: wrong " & wrong
    ' two threads use each other's forms at the same moment
    Set lane = New HomeLane
    Set t(1) = CallNew Meet(lane, 1): Set t(2) = CallNew Meet(lane, 2)
    For i = 1 To 2: t(i).Wait: wrong = wrong + t(i).Result: Next
    Say "each other's: wrong " & wrong
    ' those threads have ended, and their forms are unloaded: who uses one now loads it, and it is this thread's. A font goes on
    wrong = wrong + Gone(lane)
    Say "ended threads: wrong " & wrong
    gUntil = 10: gTicks = 0: FHomes.Timer1.Enabled = True
End Sub

' A form of this thread; the thread stays until it is closed (after Ticks ticks). How many things were wrong.
Public Function One(ByVal N As Long, ByVal Ticks As Long) As Long
    Dim i As Long, w As Long
    If gThread <> 0 Or gLoads <> 0 Then w = w + 1
    gThread = App.ThreadID: gUntil = Ticks + 1000000
    FHomes.Move 300 + (N Mod 7) * 1500, 300 + (N Mod 7) * 900
    FHomes.Caption = "Thread " & N
    FHomes.Show
    If Forms.Count <> 1 Or gLoads <> 1 Then w = w + 1
    For i = 1 To 50
        FHomes.Text1.Text = N & "." & i
        If FHomes.Text1.Text <> N & "." & i Then w = w + 1
    Next
    If gChanges <> 50 Then w = w + 1
    FHomes.Timer1.Enabled = True
    Do While gTicks < Ticks: DoEvents: Loop
    If Ticks > 1 And N Mod 2 = 0 Then
        Set gKeep = New FHomes: gKeep.Show
        If Forms.Count <> 2 Then w = w + 1
        Unload gKeep
    End If
    If Forms.Count <> 1 Or gText <> "" Then w = w + 1
    ' (it closes itself after the procedure's end)
    gUntil = gTicks + 2
    One = w
End Function

Public Function Guest(ByVal F As FHomes, ByVal Times As Long) As Long
    Dim i As Long, o As Object
    Set o = F
    For i = 1 To Times
        If i Mod 2 = 0 Then F.Text1.Text = "guest " & i Else o.Text1.Text = "guest " & i
        If F.Text1.Text <> "guest " & i Then Guest = Guest + 1
    Next
    ' (none of it was done with this thread's variables, and it has no form)
    If gChanges <> 0 Or Forms.Count <> 0 Then Guest = Guest + 1
    On Error Resume Next
    F.Text1.MaxLength = -5
    If Err.Number <> 380 Then Guest = Guest + 1: Say "error " & Err.Number
End Function

Public Function Meet(ByVal Lane As HomeLane, ByVal Which As Long) As Long
    Dim o As FHomes, i As Long
    gThread = App.ThreadID
    FHomes.Caption = "Meets " & Which: FHomes.Move 1500 * Which, 1500: FHomes.Show
    If Which = 1 Then Set Lane.A = FHomes: Set Lane.Letters = FHomes.Font Else Set Lane.B = FHomes
    Lane.Ready
    Do While Lane.N < 2: DoEvents: Loop
    If Which = 1 Then Set o = Lane.B Else Set o = Lane.A
    For i = 1 To 500
        o.Tag = Which & "." & i
        o.Text1.Text = Which & "." & i
        If o.Tag <> Which & "." & i Then Meet = Meet + 1
        If o.Text1.Text <> Which & "." & i Then Meet = Meet + 1
    Next
    Lane.Ready
    Do While Lane.N < 4: DoEvents: Loop
    ' (what the other one did here ran on this thread, with these variables)
    If gChanges <> 500 Then Meet = Meet + 1: Say "changes there " & gChanges
    Set o = Nothing
    Unload FHomes
End Function

Public Function Gone(ByVal Lane As HomeLane) As Long
    On Error Resume Next
    Lane.A.Caption = "x"
    If Err.Number <> 0 Or Lane.A.Caption <> "x" Or gLoads <> 2 Then Gone = Gone + 1: Say "ended: error " & Err.Number & ", loads " & gLoads
    Err.Clear
    Unload Lane.A
    Lane.Letters.Size = 12
    If Err.Number <> 0 Or Lane.Letters.Size <> 12 Then Gone = Gone + 1: Say "font: error " & Err.Number
    Err.Clear
    Set Lane.A = Nothing: Set Lane.B = Nothing: Set Lane.Letters = Nothing
    If Err.Number <> 0 Then Gone = Gone + 1: Say "let go: error " & Err.Number
End Function

Public Function Modal(ByVal Ticks As Long) As Long
    gThread = App.ThreadID: gUntil = Ticks
    FHomes.Timer1.Enabled = True
    FHomes.Show vbModal
    If gTicks <> Ticks Or gLoads <> 0 Then Modal = 1
End Function

' How many handles of GDI the program has (Windows).
Public Function Handles() As Long
#If Win64 And Not Linux Then
    Handles = GetGuiResources(GetCurrentProcess(), 0)
#End If
End Function

Public Sub Bad(ByVal What As String)
    Say "WRONG: " & What
End Sub

Public Sub Busy(ByVal Milliseconds As Long)
    Dim t As Double
    t = Timer
    Do While Timer - t < Milliseconds / 1000: Loop
End Sub

Public Sub Say(ByVal What As String)
    Dim f As Long
    f = FreeFile
    Open App.Path & "/Homes.txt" For Append As #f
    Print #f, What
    Close #f
End Sub
