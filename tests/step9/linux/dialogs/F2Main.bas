Attribute VB_Name = "F2Main"
Option Explicit
Sub Main()
    F2.Show
End Sub
Public Sub Say(ByVal Text As String)
    Dim n As Integer
    n = FreeFile
    Open "said.txt" For Append Shared As #n
    Print #n, Text
    Close #n
End Sub
Public Sub Threaded(ByVal Which As Long)
    Say "thread " & Which & " box " & MsgBox("From thread " & Which, vbYesNoCancel + vbInformation, "Thread " & Which)
    Say "thread " & Which & " input " & InputBox("From thread " & Which, "Thread " & Which, "t" & Which)
End Sub
Public Sub Fails(ByVal Which As Long)
    Err.Raise 13
End Sub
