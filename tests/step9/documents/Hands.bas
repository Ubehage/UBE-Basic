Attribute VB_Name = "Hands"
' The real mouse: only for test machines.
Option Explicit

#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Discard As Long) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen_ As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Button As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private mDpy As LongPtr
#Else
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Flags As Long) As Long
#End If

Public Window As Object           ' the places count from the upper left corner of what is in it, in pixels

' Over all other windows, or the clicks would go to those.
Public Sub InFront()
#If Linux = 0 Then
    SetWindowPos Window.hWnd, -1, 0, 0, 0, 0, 3
#End If
End Sub

Public Sub Go(ByVal X As Long, ByVal Y As Long)
    Dim edge As Single
    edge = (Window.Width - Window.ScaleWidth) / 2
    X = X + (Window.Left + edge) / Screen.TwipsPerPixelX
    Y = Y + (Window.Top + Window.Height - Window.ScaleHeight - edge) / Screen.TwipsPerPixelY
#If Linux Then
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTestFakeMotionEvent mDpy, -1, X, Y, 0
    XSync mDpy, 0
#Else
    SetCursorPos X, Y
    mouse_event 1, 0, 0, 0, 0
#End If
End Sub

Public Sub Button(ByVal Down As Boolean)
#If Linux Then
    XTestFakeButtonEvent mDpy, 1, -CLng(Down), 0
    XSync mDpy, 0
#Else
    mouse_event IIf(Down, 2, 4), 0, 0, 0, 0
#End If
End Sub

Public Sub Click(ByVal X As Long, ByVal Y As Long)
    Go X, Y
    Settle 0.1
    Button True
    Button False
    Settle 0.4
End Sub

' Pressed at X, moved, and let go at ToX. Returns what Robot saw before that.
Public Function Drag(ByVal X As Long, ByVal ToX As Long, ByVal Y As Long) As String
    Robot.Drag X, ToX, Y
    Do Until Robot.IsDone
        DoEvents
    Loop
    Settle 0.3
    Drag = Robot.Held
    Unload Robot
End Function

' One notch down.
Public Sub Wheel()
#If Linux Then
    XTestFakeButtonEvent mDpy, 5, 1, 0
    XTestFakeButtonEvent mDpy, 5, 0, 0
    XSync mDpy, 0
#Else
    mouse_event &H800, 0, 0, -120, 0
#End If
    Settle 0.4
End Sub

Public Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Settle 0.4
End Sub
