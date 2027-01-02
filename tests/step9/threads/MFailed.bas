Attribute VB_Name = "MFailed"
' An error that nobody handles ends a thread which has a form loaded. See README.md.
Option Explicit
#If Linux Then
Private Declare Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
#End If
Private mStarted As Double, mThere As Long, mHeld As Thread, mForm As FEnds

' (FEnds has it)
Public Sub Say(ByVal Text As String)
    If InStr(Text, "stays") > 0 Then Console.WriteLine Text
End Sub

Private Sub Pause(ByVal Milliseconds As Long)
#If Linux Then
    Dim k As Long
    k = usleep(Milliseconds * 1000)
#Else
    Sleep Milliseconds
#End If
End Sub

Private Sub Fails()
    Set mForm = New FEnds
    mForm.Tag = App.ThreadID
    mForm.Show
    DoEvents
    AtomicExchange mThere, 1
    Err.Raise 1234, "Fails", "nobody handles this"
End Sub

' The program is still there. That is right only while somebody has the Thread object.
Private Sub Late()
    Pause 5000
    Console.WriteLine "WRONG still there after 5 s"
    App.ExitCode = 9
    End
End Sub

Sub Main()
    Dim t As Thread, k As Long
    Console.Show
    Select Case Trim$(Command$)
    Case "statement"                        ' ends at once with the message, code 1
        CallNew Late
        CallNew Fails
    Case "main"                             ' the same while Main has a form too
        CallNew Late
        FEnds.Show
        CallNew Fails
    Case "letgo"                            ' the Thread object goes while the form is open: then
        CallNew Late
        Set t = CallNew Fails
        Do While AtomicAdd(mThere, 0) = 0: Pause 5: Loop
        Pause 500
        Console.WriteLine "let go"
        Set t = Nothing
        Pause 2000
        Console.WriteLine "WRONG: still there after letting go"
    Case "race"                             ' it goes at the moment of the error
        CallNew Late
        Set t = CallNew Fails
        Do While AtomicAdd(mThere, 0) = 0: Loop
        Set t = Nothing
        Pause 3000
        Console.WriteLine "WRONG: still there after letting go"
    Case "held"                             ' it is for Wait, which comes back when the form is closed; no message
        Set t = CallNew Fails
        Do While AtomicAdd(mThere, 0) = 0: Pause 5: Loop
        Pause 500
        Console.WriteLine "waits in vain: " & t.Wait(500) & ", runs: " & t.Running
        Unload mForm
        On Error Resume Next
        t.Wait
        Console.WriteLine "Wait: " & Err.Number & " " & Err.Source & " " & Err.Description
        Set t = Nothing
        Console.WriteLine "end"
    Case Else
        Console.WriteLine "which case?"
    End Select
End Sub
