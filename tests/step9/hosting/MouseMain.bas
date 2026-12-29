Attribute VB_Name = "MouseMain"
Option Explicit

#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Discard As Long) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen_ As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Button As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private mDpy As LongPtr
#Else
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Flags As Long) As Long
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
#End If

Public Sub Main()
    LogName = "Mouse.txt"
    MouseForm.Show
#If Linux = 0 Then
    SetWindowPos MouseForm.hWnd, -1, 0, 0, 0, 0, 3           ' over all other windows, or the clicks would go to those
#End If
End Sub

' Moves the mouse to a place on the screen, and with Clicks presses its left button there.
Public Sub MouseAt(ByVal X As Long, ByVal Y As Long, ByVal Clicks As Boolean)
#If Linux Then
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTestFakeMotionEvent mDpy, -1, X, Y, 0
    XSync mDpy, 0
    Settle 0.1
    If Clicks Then XTestFakeButtonEvent mDpy, 1, 1, 0: XSync mDpy, 0: Settle 0.1: XTestFakeButtonEvent mDpy, 1, 0, 0: XSync mDpy, 0
#Else
    SetCursorPos X, Y
    mouse_event 1, 0, 0, 0, 0
    Settle 0.1
    If Clicks Then mouse_event 2, 0, 0, 0, 0: Settle 0.1: mouse_event 4, 0, 0, 0, 0
#End If
    Settle 0.4
End Sub
