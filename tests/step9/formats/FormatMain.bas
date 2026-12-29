Attribute VB_Name = "FormatMain"
' DataFormat of bound controls (StdDataFormat, StdDataValue, StdDataFormats), in the .frm and by code. The standard property page: FormatForm.
Option Explicit
Private Good As Long
Private Wrong As Long
Private Heard As String

Sub Main()
    FormatForm.Show
End Sub

Public Sub Say(ByVal Text As String)
    Dim f As Integer
    f = FreeFile
    Open App.Path & "/Formats.txt" For Append As #f
    Print #f, Text
    Close #f
End Sub

Public Sub Check(ByVal What As String, ByVal Got As String, ByVal Expected As String)
    If Got = Expected Then
        Good = Good + 1
        Say "ok    " & What
    Else
        Wrong = Wrong + 1
        Say "WRONG " & What & ": " & Got & " instead of " & Expected
    End If
End Sub

Public Sub Tell(ByVal Text As String)
    Heard = Heard & IIf(Heard = "", "", ", ") & Text
End Sub

Private Function Told() As String
    Told = Heard
    Heard = ""
End Function

Public Sub Settle(ByVal Seconds As Single)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub

Public Sub Finish()
    Say Good & " good, " & Wrong & " wrong"
End Sub

' Field Name of the current record gets the value V, and all controls show it.
Private Sub Store(ByVal Name As String, ByVal V As Variant)
    FormatForm.Giver1.Rows.Fields(Name).Value = V
    FormatForm.Giver1.MoveTo FormatForm.Giver1.Rows.Current
End Sub

Private Function Held(ByVal Name As String) As String
    Dim v As Variant
    v = FormatForm.Giver1.Rows.Fields(Name).Value
    If IsNull(v) Then Held = "Null" Else Held = TypeName(v) & " " & CStr(v)
End Function

Public Sub CheckAll()
    Dim f As StdDataFormat, g As StdDataFormat, all As StdDataFormats, x As Variant, n As Long, rows1 As Object
    With FormatForm
    Set rows1 = .Giver1.Rows
    ' ---- of the .frm
    Check "a number", .Text1.Text, Format$(1, "#,##0.00")
    Check "Yes", .Text2.Text & " " & .Check1.Value, "Yes 1"
    Check "a text that is no date stays", .Label1.Caption, "one"
    Check "in DataBindings", .Plate1.Caption, Format$(1, "0.0000")
    Check "of a UserControl's own DataField", .Plate2.Caption, "001"
    Check "the members", .Text1.DataFormat.Type & " " & .Text1.DataFormat.Format & " " & .Text2.DataFormat.Type & " " & .Text2.DataFormat.NullValue, "1 #,##0.00 5 None"
    Check "of the binding", .Plate1.DataBindings("Caption").DataFormat.Format, "0.0000"
    .Giver1.MoveTo 2
    Check "No", .Text2.Text & " " & .Check1.Value, "No 0"
    Store "Active", Null
    Check "None", .Text2.Text & " " & .Check1.Value, "None 2"
    Store "Name", #2/3/2001 4:05:06 PM#
    Check "a date", .Label1.Caption, Format$(#2/3/2001#, "d MMMM yyyy")
    ' ---- what is typed goes back as the format writes it
    rows1.Fields("Name").Value = 0.5
    .Giver1.MoveTo 1
    Store "Name", 12.25
    .Free.DataField = "Name"
    Set .Free.DataSource = .Giver1
    Check "TypeName", TypeName(.Free.DataFormat) & " " & .Free.DataFormat.Type & " " & (.Free.DataFormat Is .Free.DataFormat), "StdDataFormat 0 True"
    .Free.DataFormat.Format = "#,##0.00"
    Store "Name", 1234.5
    Check "1,234.50", .Free.Text, Format$(1234.5, "#,##0.00")
    .Free.Text = Format$(98765.25, "#,##0.00")
    Check "a number with groups", Held("Name"), "Double 98765.25"
    .Free.Text = "(" & Format$(7.5, "0.0") & ")"
    Check "(7.5)", Held("Name"), "Double -7.5"
    .Free.Text = "abc"
    Check "no number", Held("Name") & " " & .Free.DataChanged, "Double -7.5 True"
    .Free.Text = ""
    Check "nothing is Null", Held("Name"), "Null"
    .Free.DataField = ""
    rows1.Fields("Name").Value = #12/24/2002 8:30:00 PM#
    .Free.DataFormat.Format = "Long Date"
    .Free.DataField = "Name"
    Check "a long date", .Free.Text, Format$(#12/24/2002#, "Long Date")
    .Free.Text = Format$(#11/5/2003#, "Long Date")
    Check "and back", Held("Name"), "Date " & CStr(#11/5/2003#)
    .Free.Text = Format$(#3/2/2004#, "Short Date") & " " & Format$(#6:07:08 PM#, "Long Time")
    Check "short, with a time", Held("Name"), "Date " & CStr(#3/2/2004 6:07:08 PM#)
    .Free.Text = Format$(#7/9/2005#, "d MMM yyyy")
    Check "a month's short name", Held("Name"), "Date " & CStr(#7/9/2005#)
    .Text2.Text = "no"
    Check "no", Held("Active") & " " & .Text2.DataChanged, "Boolean False False"
    .Text2.Text = "perhaps"
    Check "neither Yes nor No", Held("Active") & " " & .Text2.DataChanged, "Boolean False True"
    .Text2.Text = "None"
    Check "None is Null", Held("Active"), "Null"
    ' ---- one object for two controls, and its events
    Set f = New StdDataFormat
    Set .Fmt = f
    n = Len(Told())
    f.Type = fmtCustom: f.Type = fmtCustom: f.Format = "0.0"
    Check "Changed", Told(), "Changed, Changed"
    .Free.DataField = "Points"
    Set .Free.DataFormat = f
    Check "seen with the next record", .Free.Text & " " & (.Free.DataFormat Is f), Format$(#12/31/1899#, "Long Date") & " True"
    n = Len(Told())
    Set .Text1.DataFormat = f
    .Giver1.MoveTo 2
    Check "Format", Told(), "Format String Text1, Format String Free"
    Check "both", .Text1.Text & " " & .Free.Text, Format$(2, "0.0") & " " & Format$(2, "0.0")
    .Free.Text = "5"
    Check "UnFormat", Told() & " " & Held("Points"), "UnFormat 5 Free Long 5"
    .Given = 42
    .Giver1.MoveTo 1
    Check "Format gives another", .Free.Text, "42"
    .Free.Text = "9"
    Check "UnFormat too", Held("Points"), "Long 42"
    .Given = Empty
    ' ---- errors
    On Error Resume Next
    Err.Clear: Set .Free.DataFormat = Nothing: Check "Nothing", CStr(Err.Number), "5"
    Err.Clear: f.Type = 7: Check "Type 7", CStr(Err.Number), "5"
    Set x = New Collection
    Err.Clear: Set .Free.DataFormat = x: Check "another object", CStr(Err.Number), "13"
    Err.Clear: .Text2.DataField = "Name": Store "Name", "text": .Text2.DataField = "Active": .Text2.DataField = "Name"
    Check "a text is neither true nor false", CStr(Err.Number), "545"
    On Error GoTo 0
    ' ---- the collection
    Set all = New StdDataFormats
    Set g = New StdDataFormat
    all.Add f: all.Add g, "second": all.Add g, 0
    Check "StdDataFormats", all.Count & " " & (all(0) Is g) & " " & (all(1) Is f) & " " & (all("Second") Is g), "3 True True True"
    n = 0
    For Each x In all
        n = n + x.Type
    Next
    Check "For Each", CStr(n), "1"
    all.Remove "second"
    Check "Remove", CStr(all.Count), "2"
    End With
End Sub
