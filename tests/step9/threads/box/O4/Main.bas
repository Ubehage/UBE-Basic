Attribute VB_Name = "Main"
Option Explicit
Public HomeID As Long, Turns As Long, Stop1 As Long, Bars As Long
Sub Main()
    TkStart "O4", 40
    HomeID = App.ThreadID
    FMain.Show
    CallNew Boss()
    Do While AtomicAdd(Stop1, 0) = 0
        DoEvents
        AtomicAdd Turns, 1
    Loop
    Unload FMain
End Sub
Sub Many(ByVal No As Long)
    Dim i As Long, E As Ear, r As String
    Set E = New Ear
    E.Listen FMain
    For i = 1 To 500
        r = FMain.barA.Question(No & "." & i)
        If Left$(r, Len("hello " & No & "." & i & "|6|in")) <> "hello " & No & "." & i & "|6|in" Then Check False, "answer " & r
        If FMain.Say("four") < 5 Then Check False, "Say"
    Next i
    Check E.Heard >= 500, "heard " & E.Heard
    CheckIs E.Where, HomeID, "heard on the form's thread"
    E.Listen Nothing
End Sub
Sub Boss()
    Dim o As Object, e As Ear, i As Long, n As Long, t(1 To 4) As Thread
    WaitForm "O4 events"
    Check App.ThreadID <> HomeID, "a thread of its own"
    FMain.AddLine "one": CheckIs FMain.AskedOn, App.ThreadID, "a form's own Sub runs on the caller"
    CheckIs FMain.WhoRuns, App.ThreadID, "its property": CheckIs FMain.lstA.ListCount, 1, "its AddItem": CheckIs FMain.Last, "one", "its variable"
    Set o = FMain
    o.AddLine "two": CheckIs o.WhoRuns, App.ThreadID, "late bound": CheckIs o.lstA.ListCount, 2, "late AddItem"
    CheckIs FMain.barA.Here, App.ThreadID, "a UserControl's own property"
    Set o = FMain.barA
    CheckIs o.Here, App.ThreadID, "the same, late bound"
    CheckIs FMain.barA.Question("you"), "hello you|6|in2", "RaiseEvent of a UserControl"
    CheckIs FMain.barA.RanOn, App.ThreadID, "its procedure"
    CheckIs o.Question("me"), "hello me|6|in2", "the same, late bound"
    Set e = New Ear
    e.Listen FMain
    CheckIs FMain.Say("four"), 5, "RaiseEvent of a form": CheckIs e.Heard, 1, "heard once": CheckIs e.Where, HomeID, "on the form's thread"
    CheckIs FMain.Say("bad"), 4, "an error in the handler, handled there"
    Stage "long work"
    n = AtomicAdd(Turns, 0)
    FMain.LongWork
    Check AtomicAdd(Turns, 0) > n + 50, "the form is alive while its procedure works here"
    Stage "many"
    For i = 1 To 4: Set t(i) = CallNew Many(i): Next i
    For i = 1 To 4: t(i).Wait: Next i
    e.Listen Nothing
    Stage "end"
    AtomicExchange Stop1, 1
    TkDone
End Sub
