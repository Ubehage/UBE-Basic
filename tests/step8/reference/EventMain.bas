Attribute VB_Name = "EventMain"
Option Explicit
' Events of an object of a type library (ADO): WithEvents variables, connecting, moving, letting go, ByRef arguments.

Sub Say(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function Table() As ADODB.Recordset
    Dim r As ADODB.Recordset, i As Long
    Set r = New ADODB.Recordset
    r.Fields.Append "Id", adInteger
    r.Fields.Append "Name", adVarWChar, 40
    r.CursorLocation = adUseClient
    r.Open
    For i = 1 To 3
        r.AddNew
        r.Fields("Id").Value = i
        r.Fields("Name").Value = "row " & i
        r.Update
    Next
    r.MoveFirst
    Set Table = r
End Function

Sub Main()
    Dim w As Watch, w2 As Watch, r As ADODB.Recordset, i As Long
#If UBE Then
    Console.Show
#Else
    Open App.Path & "\Events.txt" For Output As #1
#End If
    Set r = Table()
    Set w = New Watch
    w.Name = "first"
    Say "-- one"
    Set w.rs = r
    r.MoveNext
    r!Name = "changed"
    r.Update
    r.MoveLast
    r.MoveNext
    Say "-- stopped by the handler"
    w.StopMoves = True
    On Error Resume Next
    r.MoveFirst
    Say "error " & (Err.Number <> 0) & " " & r.EOF
    On Error GoTo 0
    w.StopMoves = False
    Say "-- two objects"
    Set w2 = New Watch
    w2.Name = "second"
    Set w2.rs = r
    r.MoveFirst
    Say "-- first moves to the end"
    Set w.rs = w.rs
    r.MoveNext
    Say "-- first lets go"
    Set w.rs = Nothing
    r.MoveNext
    Say "-- second is gone"
    Set w2 = Nothing
    r.MoveFirst
    Say "-- one object with two variables"
    w.Both r
    r.MoveNext
    Set w = Nothing
    r.MoveFirst
    Say "-- a connection"
    Set w = New Watch
    w.Name = "third"
    w.Connect "Provider=NoSuchThing1"
    Set w = Nothing
    Say "-- many"
    For i = 1 To 2000
        Set w = New Watch
        Set w.rs = r
        If i Mod 500 <> 0 Then Set w.rs = Nothing
    Next
    Say "done"
#If UBE = 0 Then
    Close #1
#End If
End Sub
