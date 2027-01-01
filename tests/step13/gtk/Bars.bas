Attribute VB_Name = "Bars"
' Scroll bars of GTK, and the mouse on its controls: the test moves the real mouse. Bars.exe writes bars.txt (expected-bars.txt); "show" stays open.
Option Explicit

#If Win32 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, P As Any) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XTranslateCoordinates Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByRef OutX As Long, ByRef OutY As Long, ByRef Child As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Button As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private mDpy As LongPtr
#End If
Private mFile As Integer

Public Sub Tell(ByVal Text As String)
    If mFile <> 0 Then Print #mFile, Text
End Sub

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub

Private Function IsFront() As Boolean
    Dim i As Long
    For i = 1 To 4
#If Win32 Then
        If GetForegroundWindow() = GBars.hWnd Then IsFront = True: Exit Function
#Else
        If GBars.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Bars and the mouse"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

' X and Y in twips on the form.
Private Sub MoveTo(ByVal X As Long, ByVal Y As Long)
    Dim p(0 To 1) As Long
    p(0) = X / 15: p(1) = Y / 15
#If Win32 Then
    ClientToScreen GBars.hWnd, p(0)
    SetCursorPos p(0), p(1)
#Else
    Dim c As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTranslateCoordinates mDpy, GBars.hWnd, XDefaultRootWindow(mDpy), p(0), p(1), p(0), p(1), c
    XTestFakeMotionEvent mDpy, -1, p(0), p(1), 0
    XFlush mDpy
#End If
    Pause 0.15
End Sub

Private Sub Button(ByVal Number As Long, ByVal Down As Boolean)
#If Win32 Then
    mouse_event IIf(Number = 1, IIf(Down, 2, 4), IIf(Down, 8, 16)), 0, 0, 0, 0
#Else
    XTestFakeButtonEvent mDpy, IIf(Number = 1, 1, 3), -CLng(Down), 0
    XFlush mDpy
#End If
    Pause 0.1
End Sub

Private Sub Press(ByVal X As Long, ByVal Y As Long, Optional ByVal Number As Long = 1)
    MoveTo X, Y
    Button Number, True
    Button Number, False
    Pause 0.1
End Sub

Private Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Pause 0.2
End Sub

Sub Main()
    Dim i As Long
    For i = 1 To 20: GBars.List1.AddItem "Item " & i: Next
    If Command$ = "show" Then GBars.Show: Exit Sub
    mFile = FreeFile
    Open "bars.txt" For Output As #mFile
    GBars.Show
    Pause 0.8
    If IsFront() Then Rest Else Tell "The form is not the active window"
    Unload GBars
    Tell "Forms " & Forms.Count
    Close #mFile
End Sub

Private Sub Rest()
    With GBars
    Tell "-- mouse"
    Press .Command1.Left + 180, .Command1.Top + 120
    Press .Command1.Left + 180, .Command1.Top + 120, 2
    Press .Check1.Left + 180, .Check1.Top + 120
    Press 180, 120
    Press .Label1.Left + 180, .Label1.Top + 120
    Pause 0.6
    Press .Label1.Left + 180, .Label1.Top + 120
    Button 1, True
    Button 1, False
    Pause 0.6
    Press .Text1.Left + 180, .Text1.Top + 120
    Press .List1.Left + 180, .List1.Top + 120
    Pause 0.6
    Press .List1.Left + 180, .List1.Top + 120
    Tell "-- bars"
    Tell .HScroll1.Value & " " & .VScroll1.Value
    .HScroll1.SetFocus
    Keys "{RIGHT}"
    Keys "{PGDN}"
    Keys "{END}"
    Keys "{HOME}"
    .VScroll1.SetFocus
    Keys "{DOWN}"
    Keys "{PGDN}"
    .HScroll1.Value = 0
    .HScroll1.Max = 50
    .HScroll1.Value = 50
    .HScroll1.Max = 100
    .HScroll1.Value = 0
    .Scrolls = 0
    ' drag the thumb: it is at the left end
    MoveTo .HScroll1.Left + 200, .HScroll1.Top + 150
    Button 1, True
    MoveTo .HScroll1.Left + 800, .HScroll1.Top + 150
    MoveTo .HScroll1.Left + 1400, .HScroll1.Top + 150
    Tell "Scrolls " & (.Scrolls > 0) & " " & (.HScroll1.Value > 20 And .HScroll1.Value < 60)
    .HScroll1.Tag = .HScroll1.Value
    Button 1, False
    On Error Resume Next
    .HScroll1.Value = 101
    Tell Err.Number & " " & Err.Description
    End With
End Sub
