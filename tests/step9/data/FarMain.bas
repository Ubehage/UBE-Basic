Attribute VB_Name = "FarMain"
' Meter.ctl again, now as an ActiveX control of its own (UbeMeters).
Option Explicit

Sub Main()
    Dim s As String, b As Object
    On Error Resume Next
    Kill App.Path & "/" & App.Title & ".txt"
    On Error GoTo 0
    With FarForm
        .Show
        Check "first record", .Meter1.Points, 1
        .Giver1.MoveTo 2
        Check "second record", .Meter1.Points, 2
        For Each b In .Meter1.DataBindings
            s = s & b.PropertyName & "=" & b.DataField & ";"
        Next
        Check "bindable properties", s, "Points=Points;Title=;"
        .Meter1.DataBindings("Title").DataField = "Name"
        Set .Meter1.DataBindings("Title").DataSource = .Giver1
        Check "both", .Meter1.Title & " " & .Meter1.Points, "two 2"
        .Meter1.Points = 22
        Check "the control says that it changed", .Giver1.Rows.Fields("Points").Value, 22
        .Giver1.MoveTo 1
        Check "back", .Meter1.Title & " " & .Meter1.Points, "one 1"
        Settle
        If Trim$(Command$) = "stay" Then Finish: Exit Sub
        Unload FarForm
    End With
    Finish
End Sub
