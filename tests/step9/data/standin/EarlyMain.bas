Attribute VB_Name = "EarlyMain"
Option Explicit
Private f As Object

Private Sub S(ByVal Title As String, ByVal Want As String)
    Check Title, f.Seen, Want
End Sub

Sub Main()
    Dim r As DAO.Recordset, b() As Byte, v As Variant
    On Error Resume Next
    Kill App.Path & "/" & App.Title & ".txt"
    On Error GoTo 0
    Form1.Show
    Set f = CreateObject("DaoFake.FakeSet")
    On Error GoTo Bad
    Dim q As Object: Set q = f.Face
    Say "face": Say q.Name: Say q.BOF: Say q.EditMode
    Set Form1.Data1.Recordset = f.Face
    Say "set " & f.Seen
    v = f.Seen
    Set r = Form1.Data1.Recordset
    v = f.Seen
    Check "another object than DAO's", r Is f.Face, False
    v = f.Seen
    Check "RecordCount", r.RecordCount, 28: S " ", "[28]"
    Check "Type", r.Type, 27: S " ", "[27]"
    Check "Name", r.Name, "s22": S " ", "[22]"
    Check "PercentPosition", r.PercentPosition, 37.5: S " ", "[37]"
    r.PercentPosition = 12.5: Check "put", InStr(f.Seen, "[38 12.5]") > 0, True
    r.AbsolutePosition = 7: Check "put", InStr(f.Seen, "[40 7]") > 0, True
    b = r.Bookmark: Check "Bookmark", b(0), 9: v = f.Seen
    r.Bookmark = b: Check "put", InStr(f.Seen, "[10 3]") > 0, True
    r.Filter = "abc": S "Filter", "[15 abc]"
    Check "LastUpdated", r.LastUpdated, "v19": S " ", "[19]"
    Check "GetRows", r.GetRows(3), "v72": S " ", "[72 Integer]"
    r.CacheSize = 5: S "CacheSize", "[36 5]"
    r.LockEdits = False: S "LockEdits", "[21 False]"
    v = r.OpenRecordset(4) Is Nothing: S "OpenRecordset", "[50 Integer Error]"
    r.Edit: S "Edit", "[52]"
    r.FindFirst "x = 1": Check "FindFirst", InStr(f.Seen, "[53 x = 1]") > 0, True
    r.Seek "=", 5, "a": Check "Seek", InStr(f.Seen, "[61 = Integer String Error Error") > 0, True
    r.Move 3: Check "Move", InStr(f.Seen, "[65 3 Error]") > 0, True
    r.MoveNext: Check "MoveNext", InStr(f.Seen, "[59]") > 0, True
    r.MoveLast: Check "MoveLast", InStr(f.Seen, "[90 0]") > 0, True
    r.Update: Check "Update", InStr(f.Seen, "[89") > 0, True
    r.CancelUpdate: Check "CancelUpdate", InStr(f.Seen, "[88") > 0, True
    r.Requery: Check "Requery", InStr(f.Seen, "[64 Error]") > 0, True
    Check "NextRecordset", r.NextRecordset, True: S " ", "[76]"
    Check "RecordStatus", r.RecordStatus, 85: S " ", "[85]"
    Check "BatchSize", r.BatchSize, 79: r.BatchSize = 3: S " ", "[79][80 3]"
    Check "Clone", r.Clone Is Nothing, True: S " ", "[63]"
    Form1.Act = 0
    r.MoveFirst: Check "stopped", InStr(f.Seen, "[57]"), 0
    Form1.Act = 99
    Finish
    Unload Form1
    Exit Sub
Bad: Say "error " & Err.Number & " " & Err.Description: Finish: Unload Form1
End Sub
