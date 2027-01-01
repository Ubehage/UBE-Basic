Attribute VB_Name = "MBreaks"
' Carried calls under attack (compiler/DESIGN.md "Forms and threads"). See README.md.
Option Explicit

Public Type Spot
    X As Long
    Name As String
    Many() As Long
End Type

Public Gate As New Collection
Public Own As Boolean
Public What As String, Rounds As Long, Going As Boolean, Order As String
Private mGood As Long, mBad As Long, mMain As Long, mReady As Long, mHits As Long

Public Sub Say(ByVal Text As String)
    SyncLock Gate
        Open "Breaks.txt" For Append As #1
        Print #1, Text
        Close #1
    End SyncLock
End Sub

Public Sub Check(ByVal Title As String, ByVal Got As Variant, ByVal Wanted As Variant)
    SyncLock Gate
        If CStr(Got) = CStr(Wanted) Then mGood = mGood + 1 Else mBad = mBad + 1: Say "WRONG " & Title & ": " & Got & " and not " & Wanted
    End SyncLock
End Sub

' ---------------------------------------------------------------- errors

Public Sub Errors()
    Dim a() As Long, s As Spot, v As Variant, i As Long, o As Object, n As Long, g As Single, h As Single
    On Error Resume Next
10  FBreak.Text1.MaxLength = -1
    Check "Erl", Erl, 10
    Check "number", Err.Number, 380
    Check "source", Len(Err.Source) > 0, True
20  FBreak.Text1.MaxLength = 0
    Check "a good call leaves Err", Err.Number, 380
    Check "and Erl", Erl, 10
    What = "quiet": FBreak.Text1.Text = "quiet"
    Check "an event with its own errors leaves Err", Err.Number, 380
    Check "the event ran", What, "handled 11"
    Err.Clear
    Set o = FBreak.Text1
    o.Nothing_ = 5
    Check "late", Err.Number, 438
    Err.Clear
    CallByName FBreak.List1, "ListIndex", VbLet, 77
    Check "CallByName", Err.Number, 380
    Err.Clear
    n = FBreak.Many(4).Index
    Check "no element", Err.Number, 340
    Err.Clear
    On Error GoTo Handler
    n = 1
30  FBreak.List1.ListIndex = 99
    n = n + 1
40  FBreak.List1.RemoveItem 99
    n = n + 1
    Check "Resume Next went on", n, 3
    n = 0: i = -5
50  FBreak.Text1.MaxLength = i
    Check "Resume went back", FBreak.Text1.MaxLength, 5
    FBreak.Text1.MaxLength = 0
    On Error GoTo 0
    Deeper
    ' arguments
    ReDim a(0 To 2): a(1) = 5: s.Name = "spot": s.X = 3: ReDim s.Many(0 To 1)
    FBreak.Fill a, s, v
    Check "array", a(1) & " " & UBound(a), "6 4"
    Check "type", s.Name & s.X & s.Many(1), "spot!47"
    Check "variant array", v(1), "two"
    FBreak.Meter1.Give a, v
    Check "UserControl's array", a(1) & " " & v, "60 given"
    FBreak.Meter1.Value = 7
    Check "UserControl's event, ByRef", FBreak.Meter1.Value, 70
    g = 100
    FBreak.Scale (0, 0)-(g, 50): g = 0
    Check "Scale", FBreak.ScaleWidth & " " & FBreak.ScaleHeight, "100 50"
    FBreak.ScaleMode = 1
    FBreak.List1.Clear
    For i = 1 To 5: FBreak.List1.AddItem String$(i, "x"), 0: Next
    Check "optional arguments", FBreak.List1.List(0) & FBreak.List1.List(4), "xxxxxx"
    SendsKey
    Exit Sub
Handler:
    Check "Erl in the handler", Erl, Choose(n + 1, 50, 30, 40)
    If n = 0 Then n = 5: i = 5: Resume
    Resume Next
End Sub

Private Sub SendsKey()
    Dim i As Long
    FBreak.Text1.Text = "abc"
    FBreak.Text1.SelStart = 1: FBreak.Text1.SelLength = 1: FBreak.Text1.SelText = "Q"
    Check "selection", FBreak.Text1.Text, "aQc"
End Sub

' An error goes up through a procedure without a handler.
Private Sub Deeper()
    On Error GoTo Up
    Deep
    Check "the error came up", 0, 1
    Exit Sub
Up:
    Check "error of the procedure below", Err.Number & " " & Err.Description, "1234 mine"
    Resume Out
Out:
    Check "Err after Resume", Err.Number, 0
End Sub

Private Sub Deep()
    FBreak.Caption = "deep"
    Err.Raise 1234, "me", "mine"
End Sub

' ---------------------------------------------------------------- lists while forms come and go

' Who uses a form that was closed loads it again, and lives as long as that is open.
Private Sub CloseSmall()
    Dim f As Form
    On Error Resume Next
    ' (not by its number, which changes when another thread closes one, and nothing is read: that would load it again)
    For Each f In Forms
        If TypeOf f Is FSmall Then Unload f
    Next
End Sub

Public Sub ComesAndGoes()
    Dim f As FSmall, i As Long, c As Control
    For i = 1 To Rounds
        Set f = New FSmall
        Load f
        f.Tag = "x"
        Set c = f.Controls.Add("VB.TextBox", "Extra")
        c.Visible = True
        If i Mod 3 = 0 Then f.Controls.Remove "Extra"
        Unload f
        Set f = Nothing
    Next
    AtomicMore mHits
End Sub

Public Sub Lists()
    Dim f As Form, c As Control, n As Long, t As String
    On Error GoTo Gone
    Do While Going
        For Each f In Forms
            For Each c In f.Controls
                t = c.Name: n = n + 1
            Next
        Next
        Set f = Nothing: Set c = Nothing
        If n > 100000000 Then n = 0
again:
    Loop
    CloseSmall
    AtomicMore mHits
    Exit Sub
Gone:
    ' (the form may be gone by now)
    If Err.Number <> 91 And Err.Number <> 364 And Err.Number <> 365 And Err.Number <> 344 And Err.Number <> 340 Then Say "Lists: " & Err.Number & " " & Err.Description
    Resume again
End Sub

Public Sub AddsControls()
    Dim i As Long, c As Control
    For i = 1 To Rounds
        Set c = FBreak.Controls.Add("VB.Label", "L" & App.ThreadID)
        c.Caption = "label " & i
        Set c = Nothing
        FBreak.Controls.Remove "L" & App.ThreadID
    Next
    AtomicMore mHits
End Sub

Private Sub AtomicMore(ByRef N As Long)
    SyncLock Gate
        N = N + 1
    End SyncLock
End Sub

' ---------------------------------------------------------------- twenty at one form

Public Sub OneOfTwenty()
    Dim i As Long, me_ As Long
    On Error GoTo Gone
    SyncLock Gate
        mReady = mReady + 1: me_ = mReady
    End SyncLock
    For i = 1 To Rounds
        FBreak.Text1.Text = "t" & me_ & " " & i
        FBreak.List1.AddItem me_ & ":" & i
        FBreak.Line (0, me_ * 60)-(Rnd * 3000, me_ * 60), QBColor(me_ Mod 16)
        FBreak.Meter1.Value = me_
        FBreak.Many(me_ Mod 3).Caption = CStr(i)
        If i Mod 10 = 0 Then FBreak.Refresh
    Next
    AtomicMore mHits
    Exit Sub
Gone:
    ' (the form was closed after the control was found and before it was used)
    If What <> "close" Or Err.Number <> 364 Then Say "OneOfTwenty: " & Err.Number & " " & Err.Description: Exit Sub
    Resume
End Sub

' ---------------------------------------------------------------- the cost

Private Function Cost(ByVal N As Long) As Double
    Dim i As Long, x As Double
    x = Timer
    For i = 1 To N: FBreak.Label1.Tag = "a": Next
    Cost = (Timer - x) / N * 1000000
End Function

Public Sub Costs()
    Say Order & ": " & Format$(Cost(Rounds), "0.0") & " us a call"
    Going = False
End Sub

' ---------------------------------------------------------------- the end

Public Sub ManyCalls()
    Dim i As Long
    On Error GoTo Oops
    Do
        i = i + 1
        FBreak.Text1.Text = "call " & i
        mReady = i
    Loop
Oops:
    Say "ManyCalls: " & Err.Number & " " & Err.Description
End Sub

Public Sub EndsAll()
    Do Until mReady > 200: Loop
    Say "a thread ends the program"
    End
End Sub

Public Sub EndsLater()
    Dim x As Double
    x = Timer
    Do While Timer - x < 0.7: Loop
    Say "End while a modal form is open: " & FSmall.Visible
    End
End Sub

Public Sub OneCall()
    On Error GoTo Oops
    FBreak.Text1.Text = What
    Say "after the call, loaded " & Forms.Count
    If Own Then Unload FBreak
    Exit Sub
Oops:
    Say "OneCall: " & Err.Number & " " & Err.Description
End Sub

' Its form closes while it, and others, are in calls to it.
Public Sub UsesOne()
    Dim f As FSmall, i As Long
    On Error GoTo Oops
    For i = 1 To 200
        FSmall.Text1.Text = "use " & i
        If i Mod 7 = 0 Then Unload FSmall
    Next
    Unload FSmall
    AtomicMore mHits
    Exit Sub
Oops:
    Say "UsesOne: " & Err.Number & " " & Err.Description
End Sub

Public Sub ShowsModal()
    FSmall.Show vbModal
    Say "modal is over"
End Sub

' ----------------------------------------------------------------

Private Sub Wait20(T() As Thread)
    Dim i As Long
    For i = 1 To UBound(T): T(i).Wait: Next
End Sub

Sub Main()
    Dim t(1 To 20) As Thread, i As Long, u As Thread, x As Double, two(1 To 2) As Thread, n As Long
    mMain = App.ThreadID
    If Trim$(Command$) = "" Then
        Open "Breaks.txt" For Output As #1
        Close #1
    End If
    FBreak.Show
    DoEvents
    Select Case Trim$(Command$)
    Case ""
        On Error Resume Next
        Err.Raise 55
        Set u = CallNew Errors
        u.Wait
        Check "Main's Err after a wait", Err.Number, 55
        Err.Clear
        On Error GoTo 0
        Say "errors and arguments"
        Rounds = 60: Going = True
        For i = 1 To 6: Set t(i) = CallNew ComesAndGoes: Next
        For i = 7 To 8: Set t(i) = CallNew Lists: Next
        For i = 9 To 12: Set t(i) = CallNew AddsControls: Next
        For i = 1 To 12
            If i = 7 Or i = 8 Then Else t(i).Wait
        Next
        Going = False: t(7).Wait: t(8).Wait
        Check "all twelve", mHits, 12
        ' (Controls of a form that is closed loads it again)
        Do While Forms.Count > 1: Unload Forms(1): Loop
        Check "the form", Forms(0).Name, "FBreak"
        Say "lists": mHits = 0
        For i = 1 To 4: Set t(i) = CallNew UsesOne: Next
        For i = 1 To 4: t(i).Wait: Next
        Check "all four", mHits, 4
        Unload FSmall
        Say "a form that closes": mHits = 0
        Rounds = 100: mReady = 0: FBreak.List1.Clear
        For i = 1 To 20: Set t(i) = CallNew OneOfTwenty: Next
        x = Timer
        For i = 1 To 20
            Do While t(i).Running: DoEvents: Loop
            t(i).Wait
        Next
        Check "all twenty", mHits, 20
        Check "lines", FBreak.List1.ListCount, 2000
        Say "twenty"
        ' the cost
        Rounds = 20000: Order = "Main waits": Set u = CallNew Costs: u.Wait
        Rounds = 20000: Order = "Main in DoEvents": Set u = CallNew Costs
        Do While u.Running: DoEvents: Loop
        u.Wait
        Rounds = 2000: Order = "Main draws, DoEvents each time": Going = True: Set u = CallNew Costs
        Do While Going
            FBreak.Circle (Rnd * 5000, Rnd * 3000), Rnd * 1500, QBColor(Rnd * 15): n = n + 1
            DoEvents
        Loop
        u.Wait
        Say "circles meanwhile: " & IIf(n > 50, "many", n)
        Rounds = 2000: Order = "its own call on the home": Costs
        Unload FBreak
        Say "good " & mGood & ", wrong " & mBad
    Case "end"                              ' a thread says End while others are in calls, and Main waits
        Set u = CallNew ManyCalls: CallNew EndsAll: u.Wait
    Case "endloop"                          ' the same while Main is in DoEvents
        CallNew ManyCalls: CallNew EndsAll
        Do: DoEvents: Loop
    Case "mainends"                         ' Main says End while calls wait
        CallNew ManyCalls
        x = Timer
        Do While Timer - x < 0.3: Loop
        Say "Main ends the program"
        End
    Case "event", "unload", "error", "own"  ' what Text1_Change does then
        What = Trim$(Command$)
        If What = "own" Then What = "event": Own = True: Unload FBreak: FBreak.Hide: Unload FBreak: Set u = CallNew OneCall Else Set u = CallNew OneCall
        u.Wait
        Say "Main goes on, loaded " & Forms.Count
        For i = 1 To Forms.Count: Unload Forms(0): Next
    Case "alone"                            ' the error of an event, without a second thread
        What = "error": OneCall
    Case "modalend"                         ' End while a worker's modal form is open
        ' (Main's DoEvents does not come back before the modal form is closed: it is shown in there)
        CallNew ShowsModal: CallNew EndsLater
        Do: DoEvents: Loop
    Case "close"                            ' the last form is closed while threads are in calls: they load it again and go on, as Main would
        Rounds = 50: mReady = 0: What = "close"
        For i = 1 To 5: Set t(i) = CallNew OneOfTwenty: Next
        For i = 1 To 5
            Do
                Unload FBreak
            Loop Until t(i).Wait(50)
        Next
        Say "closed, all " & mHits
        Do While Forms.Count > 0: Unload Forms(0): Loop
    End Select
End Sub
