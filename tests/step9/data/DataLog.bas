Attribute VB_Name = "DataLog"
' What happened, in order, and the checks: a text file beside the program, with its name.
Option Explicit

Private mSeen As String
Private mGood As Long
Private mWrong As Long
Public Quiet As Boolean

' An event.
Public Sub Tell(ByVal What As String)
    If Not Quiet Then mSeen = mSeen & IIf(mSeen = "", "", ", ") & What
End Sub

' The events since the last time are these.
Public Sub Order(ByVal Title As String, ByVal Want As String)
    Settle
    Check Title, mSeen, Want
    mSeen = ""
End Sub

' The events since the last time, for a look at them.
Public Function TakeSeen() As String
    TakeSeen = mSeen
    mSeen = ""
End Function

' What happened until now does not matter.
Public Sub Forget()
    Settle
    mSeen = ""
End Sub

Public Sub Check(ByVal Title As String, ByVal Got As Variant, ByVal Want As Variant)
    If CStr(Got) = CStr(Want) Then mGood = mGood + 1: Say "ok    " & Title & ": " & Got Else mWrong = mWrong + 1: Say "WRONG " & Title & ": " & Got & " and not " & Want
End Sub

Public Sub Say(ByVal Text As String)
    Dim f As Integer
    f = FreeFile
    Open App.Path & "/" & App.Title & ".txt" For Append As #f
    Print #f, Text
    Close #f
End Sub

Public Sub Finish()
    Say mGood & " good, " & mWrong & " wrong"
End Sub

' Time for the messages, and for a look.
Public Sub Settle(Optional ByVal Seconds As Double = 0.15)
    Dim t As Double
    t = Timer
    Do
        DoEvents
        Sleep1
    Loop While Timer - t < Seconds And Timer >= t
End Sub

Private Sub Sleep1()
    Dim t As Double
    t = Timer
    Do While Timer - t < 0.005 And Timer >= t
    Loop
End Sub
