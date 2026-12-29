Attribute VB_Name = "Mouse"
Option Explicit
' Moves the real mouse and presses real keys: only for test machines.
#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal d As LongPtr, ByVal n As Long) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal d As LongPtr, ByVal k As LongPtr) As Byte
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal X As Long, ByVal Y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private mDisplay As LongPtr
#Else
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal f As Long, ByVal X As Long, ByVal Y As Long, ByVal d As Long, ByVal e As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal k As Byte, ByVal s As Byte, ByVal f As Long, ByVal e As LongPtr)
#End If

Public Sub ClickAt(ByVal X As Long, ByVal Y As Long)
    #If Linux Then
    If mDisplay = 0 Then mDisplay = XOpenDisplay(0)
    XTestFakeMotionEvent mDisplay, -1, X, Y, 0
    XTestFakeButtonEvent mDisplay, 1, 1, 0
    XTestFakeButtonEvent mDisplay, 1, 0, 0
    XSync mDisplay, 0
    #Else
    SetCursorPos X, Y
    mouse_event 2, 0, 0, 0, 0
    mouse_event 4, 0, 0, 0, 0
    #End If
End Sub

Public Sub PressEnter()
    #If Linux Then
    If mDisplay = 0 Then mDisplay = XOpenDisplay(0)
    XTestFakeKeyEvent mDisplay, XKeysymToKeycode(mDisplay, &HFF0D&), 1, 0
    XTestFakeKeyEvent mDisplay, XKeysymToKeycode(mDisplay, &HFF0D&), 0, 0
    XSync mDisplay, 0
    #Else
    keybd_event 13, 0, 0, 0
    keybd_event 13, 0, 2, 0
    #End If
End Sub
