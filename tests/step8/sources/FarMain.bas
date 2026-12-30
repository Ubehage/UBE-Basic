Attribute VB_Name = "FarMain"
' Controls that show what a data source in another process gives (UbeAway.exe).
Option Explicit

Private Function Both() As String
    Both = Pair.Free1.Text & "/" & Pair.Free2.Text
End Function

Sub Main()
    Dim s As UbeAway.Store
    On Error Resume Next
    Kill App.Path & "/" & App.Title & ".txt"
    On Error GoTo 0
    Pair.Show
    Set s = New UbeAway.Store
    With Pair
        .Free1.DataMember = "Men": .Free1.DataField = "Name"
        On Error Resume Next
        Set .Free1.DataSource = s
        Check "a class of another process", Err.Number & " " & Err.Description, "0 "
        On Error GoTo 0
        .Free2.DataMember = "men": .Free2.DataField = "Points"
        Set .Free2.DataSource = s
        Check "its records", Both, "Adam/5"
        s.GoTo1 2
        Check "DataMemberChanged", Both, "Bob/6"
        .Free1.Text = "Bill"
        Check "a change goes into the field", s.Men.Fields("Name").Value, "Bill"
        Settle 3
    End With
    Set s = Nothing
    Unload Pair
    Finish
End Sub
