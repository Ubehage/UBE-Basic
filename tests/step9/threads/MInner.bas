Attribute VB_Name = "MInner"
' A form with a UserControl is closed again and again while other threads use the control. Between finding the UserControl and calling it, it must be held:
' then a use gives a value, or error 364 when the form was closed meanwhile, and never another error; and no UserControl is used after its Terminate.
' Inner.txt must say "wrong 0".
Option Explicit
Public Begun As Long, Ended As Long, Dead As Long, Made As Long
Private Going As Long, Uses As Long, Gone As Long, Wrong As Long
Private Times As Long

Public Sub UsesIt(ByVal How As Long)
    Dim i As Long, g As Gauge, o As Object, v As Variant, n As Long, k As Long, s As Single
    On Error GoTo Oops
    For i = 1 To Times
        Select Case How
        Case 1: FInner.Gauge1.Value = i
        Case 2: n = FInner.Gauge1.Value
        Case 3: Set g = FInner.Gauge1: g.Value = i: Set g = Nothing
        Case 4: Set o = FInner.Gauge1: o.Value = i: Set o = Nothing
        Case 5: Set v = FInner.Gauge1: Set g = v: n = g.Value: Set g = Nothing: Set v = Nothing
        End Select
        k = AtomicAdd(Uses, 1)
        ' (the one that has loaded the form lets the others, and Main's Unload, come to it)
        DoEvents
        s = Timer
        If i Mod 4 = 0 Then
            Do While Timer = s: Loop
        End If
NextOne:
    Next
    k = AtomicAdd(Going, -1)
    Exit Sub
Oops:
    If Err.Number = 364 Then
        k = AtomicAdd(Gone, 1)
    Else
        k = AtomicAdd(Wrong, 1)
        If k <= 10 Then Say "way " & How & ": error " & Err.Number & " " & Err.Description
    End If
    Resume NextOne
End Sub

Private Sub Say(ByVal What As String)
    SyncLock FileGate
        Print #1, What
    End SyncLock
End Sub

Private Function FileGate() As Collection
    Static c As New Collection
    Set FileGate = c
End Function

Sub Main()
    Dim t(1 To 5) As Thread, i As Long, closed As Long, c As Object
    Open "Inner.txt" For Output As #1
    ' one thread: late binding to the control of a closed form loads it again
    Load FInner
    Set c = FInner.Gauge1
    Unload FInner
    c.Value = 5
    If c.Value <> 5 Or Forms.Count <> 1 Then Wrong = Wrong + 1: Say "late binding after the end of the form"
    Set c = Nothing
    FInner.Show
    Going = 5
    Times = IIf(Val(Command$) > 0, Val(Command$), 400)
    For i = 1 To 5: Set t(i) = CallNew UsesIt(i): Next
    Do While AtomicAdd(Going, 0) > 0
        DoEvents
        If Forms.Count > 0 Then Unload FInner: closed = closed + 1
    Loop
    ' (a thread lives as long as the form that it has loaded)
    Do While Forms.Count > 0: Unload Forms(0): Loop
    For i = 1 To 5: t(i).Wait: Next
    Say "uses " & Uses & ", closed under it " & Gone & ", the form closed " & IIf(closed > 50, "many times", closed & " times")
    Say "UserControls begun and not ended: " & (Begun - Ended) & ", used after the end: " & Dead
    If Begun <> Ended Then Wrong = Wrong + 1
    If Dead > 0 Then Wrong = Wrong + 1
    If closed < 50 And Times >= 400 Then Wrong = Wrong + 1
    Say "wrong " & Wrong
    Close #1
End Sub
