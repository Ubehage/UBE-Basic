Attribute VB_Name = "MShown"
' Forms of two threads show the same records of ADO, and a third thread moves and changes them. Windows only. See README.md.
Option Explicit
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Public Seen(0 To 1) As Long       ' the record that each form shows, from its Change event
Private mRecords As Object, mForms(0 To 1) As FShown, mThere As Long, mGood As Long, mBad As Long, mGate As New Collection

Private Sub Say(ByVal Text As String)
    SyncLock mGate
        Open "Shown.txt" For Append As #1
        Print #1, Text
        Close #1
    End SyncLock
End Sub

Private Sub Check(ByVal Title As String, ByVal Got As Variant, ByVal Wanted As Variant)
    If CStr(Got) = CStr(Wanted) Then mGood = mGood + 1 Else mBad = mBad + 1: Say "WRONG " & Title & ": " & Got & " and not " & Wanted
End Sub

Public Sub Has(ByVal Number As Long)
    Dim f As FShown
    Set f = New FShown
    f.Caption = "form " & Number
    f.Number = Number
    f.Tag = App.ThreadID
    Set f.txtName.DataSource = mRecords
    f.Move 400 + 4200 * Number, 400
    f.Show
    Set mForms(Number) = f
    AtomicAdd mThere, 1
End Sub

' Nobody uses the forms meanwhile: they show by themselves where the records stand.
Private Sub Alone(ByVal Number As Long)
    Dim last As Double
    mRecords.AbsolutePosition = Number
    last = Timer + 5
    Do While (AtomicAdd(Seen(0), 0) <> Number Or AtomicAdd(Seen(1), 0) <> Number) And Timer < last
        Sleep 1
    Loop
    Check "form 0 alone", AtomicAdd(Seen(0), 0), Number
    Check "form 1 alone", AtomicAdd(Seen(1), 0), Number
End Sub

Public Sub Work()
    Dim k As Long, n As Long
    On Error GoTo Failed
    For n = 1 To 3
        mRecords.MoveFirst
        For k = 1 To 20
            Check "form 0 at " & k, mForms(0).txtName.Text, "name " & k
            Check "form 1 at " & k, mForms(1).txtName.Text, "name " & k
            mRecords.MoveNext
        Next
    Next
    mRecords.AbsolutePosition = 5
    mForms(1).txtName.Text = "changed in form 1"
    mRecords.MoveNext
    ' (a form hears of a move by another thread at the next use of it, and writes then what was changed in the record that is left)
    Check "form 1 moves on", mForms(1).txtName.Text, "name 6"
    mRecords.MovePrevious
    Check "what form 1 changed is in the record", mRecords.Fields(0).Value, "changed in form 1"
    Check "and in form 0", mForms(0).txtName.Text, "changed in form 1"
    mRecords.Fields(0).Value = "another name"
    mRecords.Update
    Check "a field changed, form 0", mForms(0).txtName.Text, "another name"
    Check "a field changed, form 1", mForms(1).txtName.Text, "another name"
    For k = 7 To 16
        Alone k
    Next
Done:
    Check "events on other threads", mForms(0).Wrong + mForms(1).Wrong, 0
    Unload mForms(0)
    Unload mForms(1)
    Exit Sub
Failed:
    Check "Work", Err.Number & " " & Err.Description, ""
    Resume Done
End Sub

' Shown main: Main has the first form and is in DoEvents, else a thread whose procedure has ended.
Sub Main()
    Dim k As Long, t As Thread
    Open "Shown.txt" For Output As #1
    Close #1
    Set mRecords = CreateObject("ADODB.Recordset")
    mRecords.CursorLocation = 3
    mRecords.Fields.Append "Name", 200, 50
    mRecords.Open
    For k = 1 To 20
        mRecords.AddNew
        mRecords.Fields(0).Value = "name " & k
        mRecords.Update
    Next
    mRecords.MoveFirst
    If Trim$(Command$) = "main" Then Has 0 Else CallNew Has(0)
    CallNew Has(1)
    Do While AtomicAdd(mThere, 0) < 2: DoEvents: Loop
    Set t = CallNew Work()
    If Trim$(Command$) = "main" Then
        Do While t.Running: DoEvents: Loop
    End If
    t.Wait
    Erase mForms
    Set mRecords = Nothing
    Say "good " & mGood & ", wrong " & mBad
End Sub
