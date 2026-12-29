Attribute VB_Name = "EventsMain"
Option Explicit
' Step 4: Event, RaiseEvent and WithEvents between UBE objects (compiler/DESIGN.md "Events"). The
' scenarios and the expected logs are VB6's (vb6-lang/measure/m88-events/Tests.bas and results.txt);
' the part after "carry" is UBE's own.

Private LogText As String
Private Fails As Long

Public Sub Log(ByVal S As String)
    If LogText <> "" Then LogText = LogText & " | "
    LogText = LogText & S
End Sub

Private Sub Flush(ByVal Title As String, ByVal Want As String)
    If LogText = Want Then
        Console.WriteLine "ok " & Title
    Else
        Console.WriteLine "FAIL " & Title & ": got [" & LogText & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
    LogText = ""
End Sub

Private Sub Chk(ByVal Title As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Title
    Else
        Console.WriteLine "FAIL " & Title & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub

Private Function MakeSink(ByVal Name As String, ByVal S As Src) As Sink
    Set MakeSink = New Sink
    MakeSink.Name = Name
    MakeSink.Attach S
End Function

Sub Main(): Console.Show
    Dim s As Src, s2 As Src, a As Sink, b As Sink, c As Sink, r As String
    On Error Resume Next
    ' ---- order
    Set s = New Src: s.Name = "s"
    Flush "RaiseEvent in Class_Initialize", ""
    r = s.Fire(1): Flush "no sinks: Fire 1 gives " & r, "after raise 1 s=< N=1"
    Chk "Fire 1", r, "<"
    Set a = MakeSink("a", s): Set b = MakeSink("b", s): Set c = MakeSink("c", s)
    r = s.Fire(2): Flush "a, b, c attached: Fire 2", "a got 2 s=< | b got 2 s=<a | c got 2 s=<ab | after raise 2 s=<abc N=2"
    Chk "Fire 2", r, "<abc"
    s.FirePing: Flush "Ping (no handler in Sink)", ""
    ' ---- detach
    b.Mode = "detach"
    r = s.Fire(3): Flush "b detaches in its handler: Fire 3", "a got 3 s=< | b got 3 s=<a | c got 3 s=<ab | after raise 3 s=<abc N=3"
    r = s.Fire(4): Flush "then Fire 4", "a got 4 s=< | c got 4 s=<a | after raise 4 s=<ac N=4"
    b.Attach s
    r = s.Fire(5): Flush "b attached again: Fire 5", "a got 5 s=< | c got 5 s=<a | b got 5 s=<ac | after raise 5 s=<acb N=5"
    a.Attach s
    r = s.Fire(6): Flush "a attached again to the same source: Fire 6", "c got 6 s=< | b got 6 s=<c | a got 6 s=<cb | after raise 6 s=<cba N=6"
    a.Mode = "reattach"
    r = s.Fire(7): Flush "a does Set W = W in its handler: Fire 7", "c got 7 s=< | b got 7 s=<c | a got 7 s=<cb | a got 7 s=<cba | after raise 7 s=<cbaa N=7"
    r = s.Fire(8): Flush "then Fire 8", "c got 8 s=< | b got 8 s=<c | a got 8 s=<cb | after raise 8 s=<cba N=8"
    ' ---- reenter
    b.Mode = "reenter"
    r = s.Fire(9): Flush "b raises again from its handler: Fire 9", "c got 9 s=< | b got 9 s=<c | c got 109 s=< | b got 109 s=<c | a got 109 s=<cb | after raise 109 s=<cba N=109 | b inner returns <cba | a got 9 s=<cb | after raise 9 s=<cba N=9"
    ' ---- direct
    c.CallDirect: Flush "c calls its handler directly", "c got 99 s=d | direct t=dc"
    ' ---- lifetime
    Set c = Nothing: Flush "Set c = Nothing (c is still attached)", "term sink c"
    r = s.Fire(10): Flush "then Fire 10", "b got 10 s=< | a got 10 s=<b | after raise 10 s=<ba N=10"
    a.Detach: b.Detach
    r = s.Fire(11): Flush "a and b detached: Fire 11", "after raise 11 s=< N=11"
    Set s2 = New Src: s2.Name = "s2"
    Set a = MakeSink("a2", s2)
    Set s2 = Nothing: Flush "Set s2 = Nothing (a2 still holds it)", "term sink a"
    a.Detach: Flush "a2 detaches", "term src s2"
    Set s2 = New Src: s2.Name = "s3"
    Set a = MakeSink("a3", s2)
    a.Mode = "lastref"
    Set b = Nothing
    r = s2.Fire(12): Flush "a3's handler drops W, s3 still held by the caller: Fire 12", "term sink a2 | term sink b | a3 got 12 s=< | a3 dropped W | after raise 12 s=<a3 N=12"
    Set s2 = Nothing: Flush "Set s2 = Nothing", "term src s3"
    Set s2 = New Src: s2.Name = "s4"
    Set a = MakeSink("a4", s2)
    a.Mode = "lastref"
    r = CallFire(s2): Flush "a4's handler drops the last reference but the one in CallFire", "term sink a3 | a4 got 13 s=< | a4 dropped W | after raise 13 s=<a4 N=13"
    Set a = Nothing: Flush "Set a = Nothing", "term sink a4"
    Set s = Nothing: Flush "Set s = Nothing", "term src s"
    ' ---- more
    Set s = New Src: s.Name = "t"
    Set a = New Sink: a.Name = "r"
    a.AttachByRef s: Flush "W given to a ByRef parameter that is set: W holds " & a.Holds, ""
    Chk "W after the ByRef parameter was set", a.Holds, "Nothing"
    r = s.Fire(20): Flush "then Fire 20", "after raise 20 s=< N=20"
    Dim x As Src
    Set x = New X
    Err.Clear
    a.Attach x
    Chk "Set W = an object of a class that implements Src", Err.Number & " " & Err.Description & ", W holds " & a.Holds, _
        "459 Object or class does not support the set of events, W holds Nothing"
    Err.Clear
    a.Attach s
    a.Attach x
    Chk "459 again, W keeps what it had", Err.Number & " " & a.Holds, "459 an object"
    Err.Clear
    r = s.Fire(21): Flush "and it is still connected: Fire 21", "r got 21 s=< | after raise 21 s=<r N=21"
    Set a = Nothing: Set s = Nothing: Flush "both released", "term sink r | term src t"
    ' ---- carry: ByVal String and object, ByRef array and Long, two handlers (UBE's own)
    Dim arr(1 To 2) As Long, total As Long
    Set s = New Src: s.Name = "u"
    Set a = MakeSink("p", s): Set b = MakeSink("q", s)
    arr(1) = 5: total = 1
    s.FireCarry "hi", arr, total
    Flush "carry to p and q", "p carry hi! from u arr 5 total 1 | q carry hi! from u arr 6 total 11 | after carry hi arr 7 total 21"
    Chk "arr after carry", CStr(arr(1)), "7"
    Chk "total after carry", CStr(total), "21"
    ' ---- a Public WithEvents variable, set from outside; a Public Static handler with another letter case
    Dim pb As Pub
    Set pb = New Pub
    Set pb.P = s
    pb.UseQ s
    s.FirePing: Flush "Ping to Pub", "pub ping u | pub q ping 1"
    s.FirePing: Flush "Ping again", "pub ping u | pub q ping 2"
    Chk "pb.P is s", CStr(pb.P Is s), "True"
    pb.q_ping: Flush "the Static handler called directly", "pub q ping 3"
    Set pb.P = Nothing
    s.FirePing: Flush "P let go", "pub q ping 4"
    Set pb = Nothing: Flush "Pub released (Q still connected)", "term pub"
    s.FirePing: Flush "nothing left for Ping", ""
    Set a = Nothing: Set b = Nothing: Set s = Nothing
    Flush "the end", "term sink p | term sink q | term src u"
    If Fails = 0 Then Console.WriteLine "all ok" Else Console.WriteLine Fails & " FAILED"
End Sub

' Fires through a ByVal parameter.
Private Function CallFire(ByVal S As Src) As String
    Dim x As Src
    CallFire = S.Fire(13)
End Function
