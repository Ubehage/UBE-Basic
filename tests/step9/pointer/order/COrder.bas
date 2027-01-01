Attribute VB_Name = "COrder"
Option Explicit
' The order and number of MouseDown, Click and MouseUp when Click lets messages run or takes the control away (README.md). Real clicks of the mouse.
#If Linux Then
Private Declare PtrSafe Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare PtrSafe Function XSync Lib "libX11.so.6" (ByVal d As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare PtrSafe Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare PtrSafe Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare PtrSafe Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Private mDisplay As LongPtr
#Else
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
#If Win64 Then
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal W As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal CX As Long, ByVal CY As Long, ByVal F As Long) As Long
#Else
Private Declare Function SetWindowPos Lib "user32" (ByVal W As Long, ByVal After As Long, ByVal X As Long, ByVal Y As Long, ByVal CX As Long, ByVal CY As Long, ByVal F As Long) As Long
#End If
Private Declare Sub mouse_event Lib "user32" (ByVal F As Long, ByVal X As Long, ByVal Y As Long, ByVal D As Long, ByVal E As Long)
Private Declare Sub keybd_event Lib "user32" (ByVal K As Byte, ByVal S As Byte, ByVal F As Long, ByVal E As Long)
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
#End If
Private mSeen As String, mWhat As Long, mMissed As Long

Public Sub Note(ByVal Name As String)
    mSeen = mSeen & " " & Name
End Sub

Public Sub Pause(ByVal Seconds As Single)
    Dim t As Single
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
        #If Linux Then
        usleep 5000
        #Else
        Sleep 5
        #End If
    Loop
End Sub

Private Sub MoveTo(ByVal f As FTry, ByVal X As Single, ByVal Y As Single)
    Dim px As Long, py As Long, edge As Single
    edge = (f.Width - f.ScaleWidth) / 2
    px = (f.Left + edge + X) / Screen.TwipsPerPixelX
    py = (f.Top + f.Height - f.ScaleHeight - edge + Y) / Screen.TwipsPerPixelY
    #If Linux Then
    XTestFakeMotionEvent mDisplay, -1, px, py, 0
    XSync mDisplay, 0
    #Else
    SetCursorPos px, py
    #End If
    Pause 0.1
End Sub

Private Sub Press(ByVal Down As Boolean)
    #If Linux Then
    XTestFakeButtonEvent mDisplay, 1, IIf(Down, 1, 0), 0
    XSync mDisplay, 0
    #Else
    mouse_event IIf(Down, 2, 4), 0, 0, 0, 0
    #End If
End Sub

Public Sub PressEnter()
    #If Linux Then
    XTestFakeKeyEvent mDisplay, 36, 1, 0
    XTestFakeKeyEvent mDisplay, 36, 0, 0
    XSync mDisplay, 0
    #Else
    keybd_event 13, 28, 0, 0
    keybd_event 13, 28, 2, 0
    #End If
End Sub

Public Sub InClick(ByVal f As FTry, ByVal c As Object)
    Dim t As Single
    Note "Click("
    Select Case mWhat
    Case 1
        t = Timer
        Do While Timer - t < 0.1: DoEvents: Loop
    Case 2
        FHelp.Timer1.Enabled = True
        MsgBox "in Click", , "Box"
    Case 3: FModal.Show vbModal
    Case 4: c.Enabled = False
    Case 5: c.Visible = False
    Case 6
        On Error Resume Next
        Unload f
        If Err.Number <> 0 Then Note "error " & Err.Number
    Case 7: c.Enabled = False: DoEvents: c.Enabled = True
    Case 8: c.Visible = False: DoEvents: c.Visible = True
    Case 9: f.Hide
    End Select
    Note ")"
End Sub

' One click, or two quick ones. A click that nothing saw is made again: it came before the window was ready.
Private Function Try(ByVal Name As String, ByVal What As Long, ByVal Times As Long) As String
    Dim k As Long
    For k = 1 To 3
        Try = TryOnce(Name, What, Times)
        If Try <> "" Then Exit For
        mMissed = mMissed + 1
    Next k
End Function

Private Function TryOnce(ByVal Name As String, ByVal What As Long, ByVal Times As Long) As String
    Dim f As FTry, c As Object, i As Long
    Set f = New FTry
    Load f
    Set c = f.Controls(Name)
    f.Show
    #If Linux Then
    #Else
    SetWindowPos f.hWnd, -1, 0, 0, 0, 0, 3      ' above every other window
    #End If
    Pause 0.1
    mWhat = What: mSeen = ""
    If Name = "Combo1" Then
        MoveTo f, c.Left + c.Width - 120, c.Top + c.Height / 2
        Press True: Pause 0.05: Press False: Pause 0.3
        MoveTo f, c.Left + 600, c.Top + c.Height + 240
        Press True: Pause 0.05: Press False
    Else
        MoveTo f, c.Left + 600, c.Top + 300
        For i = 1 To Times
            Press True
            If Times = 1 Then Pause 0.05
            Press False
        Next i
    End If
    Pause 0.4
    TryOnce = Trim$(mSeen)
    mWhat = 0
    If InStr(mSeen, "Unload") = 0 Or InStr(mSeen, "error") > 0 Then Unload f
    Set f = Nothing
    Pause 0.05
End Function

Private Sub Tell(ByVal Text As String)
    Open App.Path & "/clickorder.txt" For Append As #1
    Print #1, Text
    Close #1
End Sub

Sub Main()
    Dim n As Variant, k As Long, i As Long, s As String, r As String, what As Variant, only As String
    #If Linux Then
    mDisplay = XOpenDisplay(0)
    #End If
    what = Array("nothing", "DoEvents for 0.1 s", "MsgBox", "a modal form", "Enabled = False", "Visible = False", "Unload", "off, DoEvents, on", "hidden, DoEvents, shown", "the form's Hide")
    only = LCase$(Trim$(Command$))
    FHelp.Show
    For Each n In Array("Command1", "Command2", "Check1", "Option1", "List1", "List2", "Combo1", "Picture1", "Label1")
        If only <> "" And InStr(" " & only & " ", " " & LCase$(n) & " ") = 0 Then GoTo Skip
        For k = 0 To 9
            r = Try(n, k, 1)
            For i = 2 To 2
                s = Try(n, k, 1)
                If s <> r Then r = r & " / " & s
            Next i
            Tell n & ", " & what(k) & ": " & r
        Next k
        If n <> "Combo1" Then
            Tell n & ", two quick clicks: " & Try(n, 0, 2)
            Tell n & ", two quick clicks, DoEvents for 0.1 s: " & Try(n, 1, 2)
        End If
Skip:
    Next n
    If mMissed > 0 Then Tell "(" & mMissed & " clicks that nothing saw)"
    Unload FHelp
End Sub
