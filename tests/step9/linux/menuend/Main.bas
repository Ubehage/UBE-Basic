Attribute VB_Name = "MainEnd"
' How an open menu ends when something else than the user ends it. One run for each way (the argument); it adds its lines to results.txt.
' plain, bar, sub, popup, box, modal, ask, input: the program waits to be ended by a signal. The others end by themselves. Without one: see run.sh.
' ask and input: a MsgBox and an InputBox of Main; their code must not go on, as there is no answer. On Windows "end ask" starts the program with ask and
' tells its windows that the session ends.
Option Explicit

#If Win32 Then
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As Long)
Private Declare Function EnumWindows Lib "user32" (ByVal Proc As LongPtr, ByVal Data As LongPtr) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef Id As Long) As Long
Private Declare Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr, ByVal Flags As Long, ByVal Milliseconds As Long, ByRef Result As LongPtr) As LongPtr
Private mPid As Long, mTell As Long
#End If
Public Mode As String

Public Sub Main()
    Dim t As Single, f As FEnd
    Mode = LCase$(Trim$(Command$))
    If Mode = "taker" Then Taker: Exit Sub
#If Win32 Then
    If Left$(Mode, 4) = "end " Then EndOther Mid$(Mode, 5): Exit Sub
#End If
    Say Mode
    FEnd.Show
    Pump 300
#If Win32 Then
    keybd_event 18, 0, 0, 0: keybd_event 18, 0, 2, 0          ' (Windows lets only a program that has had a key come to the front)
#End If
    AppActivate FEnd.Caption
    Pump 700
    FEnd.Early.Enabled = True: FEnd.Late.Enabled = True
    Select Case Mode
    Case "bar", "box", "unload", "esc", "away": SendKeys "%f"
    Case "sub", "unloadsub": SendKeys "%fm"
    Case "popup", "unloadpopup": FEnd.PopupMenu FEnd.mnuFile: Say "  PopupMenu is over"
    Case "ask"
        Say "  MsgBox of Main"
        Say "  went on with " & MsgBox("The answer?", vbYesNo, "Ask")
        FEnd.Caption = "again"
    Case "input"
        Say "  InputBox of Main"
        Say "  went on with " & InputBox("The answer?", "Ask", "none")
        FEnd.Caption = "again"
    Case "modal"
        FEnd.Early.Enabled = False
        Set f = New FEnd
        f.Early.Enabled = True
        f.Show vbModal
        Say "  Show is over"
    End Select
    ' a DoEvents that takes long is one that a menu runs in
    t = Timer
    Do While Forms.Count > 0 And Timer < t + 4
        If Slow() Then Say "  DoEvents came back from the menu"
    Loop
    Say "  at the end: " & Forms.Count & " forms"
    If Forms.Count > 0 Then Unload FEnd
End Sub

Private Function Slow() As Boolean
    Dim t As Single
    t = Timer
    DoEvents
    Slow = Timer > t + 0.5
End Function

Private Sub Pump(ByVal Milliseconds As Long)
    Dim t As Single
    t = Timer
    Do While Timer < t + Milliseconds / 1000: DoEvents: Loop
End Sub

#If Win32 Then
Private Function TellWindow(ByVal hWnd As LongPtr, ByVal Data As LongPtr) As Long
    Dim id As Long, r As LongPtr
    GetWindowThreadProcessId hWnd, id
    If id = mPid Then SendMessageTimeoutW hWnd, mTell, IIf(mTell = 22, 1, 0), 0, 2, 3000, r
    TellWindow = 1
End Function

Private Sub EndOther(ByVal How As String)
    mPid = Shell(App.Path & "\" & App.EXEName & " " & How, vbNormalFocus)
    Pump 4000
    mTell = 17: EnumWindows AddressOf TellWindow, 0
    mTell = 22: EnumWindows AddressOf TellWindow, 0
    Pump 1000
    Mode = "-"
    mTell = 0
    On Error Resume Next
    AppActivate mPid
    Say "  the program is " & IIf(Err.Number = 0, "still there", "gone")
End Sub
#End If

' Another program that takes the keys for two seconds.
Private Sub Taker()
    FEnd.Caption = "Taker"
    FEnd.Move 9000, 5000
    FEnd.Show
    On Error Resume Next
    AppActivate "Taker"
    Pump 2000
    Mode = ""
    Unload FEnd
End Sub

Public Sub Say(ByVal Text As String)
    Dim n As Integer
    If Mode = "taker" Or Mode = "" Then Exit Sub
    n = FreeFile
    Open App.Path & "/results.txt" For Append As #n
    Print #n, Text
    Close #n
End Sub
