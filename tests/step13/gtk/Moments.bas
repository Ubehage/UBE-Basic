Attribute VB_Name = "Moments"
' Answers that come when they come, not after a fixed time: a submenu that is opened twice in a moment, a click on the item of an open one, the place of a window that was
' moved just now, text that Change selects, the keys after a menu. Moments writes moments.txt (expected-moments.txt). It moves the real mouse.
Option Explicit
#If Win32 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal w As LongPtr, ByVal a As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal f As Long) As Long
Private Declare Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal f As Long, ByVal x As Long, ByVal y As Long, ByVal d As Long, ByVal e As LongPtr)
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal d As LongPtr) As Long
Private Declare Function XMoveWindow Lib "libX11.so.6" (ByVal d As LongPtr, ByVal w As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private mD As LongPtr
#End If
Public Subs As Long, Picks As Boolean

Private Sub Turn(ByVal S As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + S: DoEvents: Loop
End Sub

Private Sub Say(ByVal S As String)
    Open "moments.txt" For Append As #1
    Print #1, S
    Close #1
End Sub

' As the user moves it: the program does not know.
Private Sub Shove(ByVal X As Long, ByVal Y As Long)
#If Win32 Then
    SetWindowPos GMoment.hWnd, 0, X, Y, 0, 0, 21
#Else
    If mD = 0 Then mD = XOpenDisplay(0)
    XMoveWindow mD, GMoment.hWnd, X, Y: XFlush mD
#End If
End Sub

Private Sub MouseTo(ByVal X As Long, ByVal Y As Long, Optional ByVal Wait As Double = 0.3)
    ' (in two steps, as no hand moves it in one)
#If Win32 Then
    SetCursorPos X, Y - 2: Turn 0.02
    SetCursorPos X, Y
#Else
    If mD = 0 Then mD = XOpenDisplay(0)
    XTestFakeMotionEvent mD, -1, X, Y - 2, 0: XFlush mD: Turn 0.02
    XTestFakeMotionEvent mD, -1, X, Y, 0: XFlush mD
#End If
    Turn Wait
End Sub

Private Sub Click()
#If Win32 Then
    mouse_event 2, 0, 0, 0, 0: Turn 0.15: mouse_event 4, 0, 0, 0, 0
#Else
    XTestFakeButtonEvent mD, 1, 1, 0: XFlush mD: Turn 0.15: XTestFakeButtonEvent mD, 1, 0, 0: XFlush mD
#End If
    Turn 0.5
End Sub

Sub Main()
    Dim x As Long, y As Long, i As Long, k As Long
    If Dir$("moments.txt") <> "" Then Kill "moments.txt"
    MouseTo 900, 650
    GMoment.Show
    AppActivate "Moments of GTK"
    Turn 1
    GMoment.Move 1500, 1500: Turn 0.7
    Say "Left and Top: " & GMoment.Left \ 15 & " " & GMoment.Top \ 15
    GMoment.Move 3000, 1500
    Say "at once after Move: " & GMoment.Left \ 15 & " " & GMoment.Top \ 15
    Turn 0.15
    Shove 260, 140
    Turn 0.15
    Say "moved by the user a moment later: " & GMoment.Left \ 15 & " " & GMoment.Top \ 15
    Turn 0.6

    x = GMoment.Left / 15: y = GMoment.Top / 15
    MouseTo x + 24, y + 44: Click
    Subs = 0
    For i = 62 To 110 Step 8
        MouseTo x + 40, y + i
        If Subs > 0 Then Exit For
    Next
    i = y + i + 6
    Say "the mouse on the item: " & Subs & " times"
    If Command$ = "menu" Then MouseTo x + 40, i + 28, 9: Unload GMoment: Exit Sub
    Subs = 0
    MouseTo x + 40, i + 28, 0.5: MouseTo x + 40, i, 0.5
    Say "on the next one and back, slowly: " & Subs & " times"
    ' (on a busy computer both moves may come to GTK as one: then it has nothing to open)
    For k = 1 To 3
        Subs = 0
        MouseTo x + 40, i + 28, 0.1: MouseTo x + 40, i, 0.5
        If Subs > 0 Then Exit For
    Next
    Say "and fast: " & Subs & " times"
    Turn 0.5: Subs = 0
    Click
    Say "a click on it, which is open: " & Subs & " times"
    Subs = 0
    Click
    Say "and another one: " & Subs & " times"
    MouseTo x + 300, y + 200: Click
    Turn 0.3
    SendKeys "k", True: Turn 0.3
    Say "the key after the menus: " & GMoment.Text1.Text

    Picks = True
    GMoment.Text1.Text = "": GMoment.Text1.SetFocus: Turn 0.3
    SendKeys "a", True: Turn 0.3: SendKeys "b", True: Turn 0.3: SendKeys "c", True: Turn 0.8
    Say "Change selects, one line: " & GMoment.Text1.Text & ", selected " & GMoment.Text1.SelLength
    GMoment.Text2.SetFocus: Turn 0.3
    SendKeys "a", True: Turn 0.3: SendKeys "b", True: Turn 0.3: SendKeys "c", True: Turn 0.8
    Say "and several lines: " & GMoment.Text2.Text & ", selected " & GMoment.Text2.SelLength
    SendKeys "defg", False: Turn 0.8
    Say "fast: " & GMoment.Text2.Text & ", selected " & GMoment.Text2.SelLength
    Unload GMoment
End Sub
