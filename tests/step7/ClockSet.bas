Attribute VB_Name = "ClockSet"
Option Explicit
' The statements that set the clock: Date = , Time = , Date$ = , Time$ = . RUN IT ONLY IN A VIRTUAL MACHINE: with "set" it sets the
' system's clock (and puts it back at the end); without, it gives only values that are refused before that. A user who may not
' set the clock gets error 70 for each line of "set".
Private mGood As Long, mBad As Long

Private Sub Check(ByVal What As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        mGood = mGood + 1
    Else
        mBad = mBad + 1
        Console.WriteLine What & ": " & Got & ", not " & Want
    End If
End Sub

Private Function DateIs(ByVal V As Variant) As Long
    On Error Resume Next
    Date = V
    DateIs = Err.Number
End Function

Private Function TimeIs(ByVal V As Variant) As Long
    On Error Resume Next
    Time = V
    TimeIs = Err.Number
End Function

Private Function DateTextIs(ByVal S As String) As Long
    On Error Resume Next
    Date$ = S
    DateTextIs = Err.Number
End Function

Private Function TimeTextIs(ByVal S As String) As Long
    On Error Resume Next
    Time$ = S
    TimeTextIs = Err.Number
End Function

Private Sub Wrong()
    Dim v As Variant
    For Each v In Array("", " ", "abc", "1", "1-2", "1-2/2000", "1/2-2000", "1-2-2000x", "13-1-2000", "0-1-2000", "2-30-2000", "2-0-2000", _
        "1.2.2000", "-1-2-2000", "2000-01-02", "1-2-20001")
        Check "Date$ " & v, DateTextIs(v), 5
    Next
    For Each v In Array("", "x", "24", "24:00", "1:60", "1:2:60", "1:2:3:4", "1:", "1:2:", "1 PM", "1:2 3", ":1", "123", "1.5")
        Check "Time$ " & v, TimeTextIs(v), 5
    Next
    For Each v In Array(Null, Empty, 5, 36526.5, True, "", "5", "36526", "1/2/2000", "2000-02-30", "2000-13-01")
        Check "Date " & v, DateIs(v), 13
        Check "Time " & v, TimeIs(v), 13
    Next
    Check "Date year 1", DateIs(DateSerial(1, 1, 1)) <> 0, True
End Sub

Private Function Near(ByVal D As Date) As String
    If Abs(DateDiff("s", D, Now)) < 5 Then Near = "near" Else Near = Now
End Function

Private Sub Sets()
    Dim old As Date, t As Date
    old = Now
    If DateIs(old) = 70 Then
        Check "Time", TimeIs(old), 70
        Check "Date$", DateTextIs(Date$), 70
        Check "Time$", TimeTextIs(Time$), 70
        Check "not changed", Near(old), "near"
        Console.WriteLine "this user may not set the clock"
        Exit Sub
    End If
    t = Time
    Date = #5/6/2031#
    Check "Date", Near(#5/6/2031# + t), "near"
    Date = "2032-02-29 11:12:13"
    Check "Date text", Near(#2/29/2032# + t), "near"
    Date$ = " 7/8/29" & vbTab
    Check "Date$", Near(#7/8/2029# + t), "near"
    Date$ = "12-1-2030"
    Check "Date$ 2", Near(#12/1/2030# + t), "near"
    Date$ = Date$
    Time = #1:02:03 AM#
    Check "Time", Near(#12/1/2030 1:02:03 AM#), "near"
    Time = "2001-01-01 14:15"
    Check "Time text", Near(#12/1/2030 2:15:00 PM#), "near"
    Time$ = "4:5"
    Check "Time$", Near(#12/1/2030 4:05:00 AM#), "near"
    Time$ = " 23:06:07 "
    Check "Time$ 2", Near(#12/1/2030 11:06:07 PM#), "near"
    Time$ = "9"
    Check "Time$ 3", Near(#12/1/2030 9:00:00 AM#), "near"
    Calendar = vbCalHijri
    Date$ = "1-1-48"
    Calendar = vbCalGreg
    Check "Hijri Date$", Near(#6/16/2026 9:00:00 AM#), "near"
    Date = old
    Time = old
    Check "back", Near(old), "near"
End Sub

Public Sub Main(): Console.Show
    Wrong
    If Trim(Command) = "set" Then Sets
    Console.WriteLine mGood & " passed, " & mBad & " failed"
End Sub
