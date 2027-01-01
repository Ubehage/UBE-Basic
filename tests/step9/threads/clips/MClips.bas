Attribute VB_Name = "MClips"
' Eight threads use the Clipboard at the same time: each member is done as a whole, so nothing else than a whole text of one of them comes back.
Option Explicit
Private mPen As New Mutex, mWrong As Long, mUses As Long

Sub Main()
    Dim t(1 To 8) As Thread, i As Long
    Open "Clips.txt" For Output As #1
    Clipboard.Clear
    Clipboard.SetText String$(40, "1")
    For i = 1 To 8: Set t(i) = CallNew Uses(i): Next
    For i = 1 To 8: t(i).Wait: Next
    Clipboard.Clear
    Check Clipboard.GetText = "", "a text after Clear"
    Clipboard.SetText "end"
    Check Clipboard.GetText = "end", "the text at the end: " & Clipboard.GetText
    Note "uses " & mUses
    Note "good " & mUses - mWrong & ", wrong " & mWrong
    Close #1
End Sub

Sub Uses(ByVal K As Long)
    Dim i As Long, s As String, n As Long
    On Error GoTo Failed
    For i = 1 To 200
        Select Case (i + K) Mod 4
        Case 0
            Clipboard.SetText String$(10 + (i * 37) Mod 3000, CStr(K))
        Case 1, 2
            s = Clipboard.GetText
            n = Len(s)
            Check n = 0 Or s = String$(n, Left$(s, 1)), "a text of two threads"
        Case 3
            If Clipboard.GetFormat(vbCFText) Then AtomicAdd n, 1
            If i Mod 20 = 3 Then Clipboard.SetText "{\rtf1 " & K & "}", vbCFRTF: s = Clipboard.GetText(vbCFRTF)
        End Select
        AtomicAdd mUses, 1
    Next
    Exit Sub
Failed:
    Check False, "error " & Err.Number & ", " & Err.Description
    Resume Next
End Sub

Private Sub Check(ByVal Good As Boolean, ByVal What As String)
    If Good Then Exit Sub
    If AtomicAdd(mWrong, 1) < 20 Then Note "WRONG: " & What
End Sub

Private Sub Note(ByVal Text As String)
    SyncLock mPen
        Print #1, Text
        Flush #1
    End SyncLock
End Sub
