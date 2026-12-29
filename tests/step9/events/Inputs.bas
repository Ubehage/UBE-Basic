Attribute VB_Name = "Inputs"
' Moves the mouse and presses keys, on both systems, from a thread of its own (the program itself may be inside a loop of the system).
Option Explicit
#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal d As LongPtr, ByVal n As Long) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal d As LongPtr, ByVal k As LongPtr) As Byte
Private Declare Function poll Lib "libc.so.6" (ByVal Fds As LongPtr, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Dpy As LongPtr
#Else
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal flags As Long, ByVal dx As Long, ByVal dy As Long, ByVal data As Long, ByVal extra As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal vk As Byte, ByVal scan As Byte, ByVal flags As Long, ByVal extra As LongPtr)
Private Declare Function MapVirtualKeyW Lib "user32" (ByVal c As Long, ByVal t As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
#End If

Public Sub Pause(ByVal ms As Long)
    #If Linux Then
    poll 0, 0, ms
    #Else
    Sleep ms
    #End If
End Sub

Public Sub MouseTo(ByVal X As Long, ByVal Y As Long)
    #If Linux Then
    If Dpy = 0 Then Dpy = XOpenDisplay(0)
    XTestFakeMotionEvent Dpy, -1, X, Y, 0: XSync Dpy, 0
    #Else
    SetCursorPos X, Y
    mouse_event 1, 0, 0, 0, 0
    #End If
    Pause 40
End Sub

' Which: 1 left, 2 right, 4 middle, 8 and 16 the side buttons.
Public Sub Press(ByVal Which As Long, ByVal IsDown As Boolean)
    #If Linux Then
    Dim b As Long
    b = Switch(Which = 1, 1, Which = 2, 3, Which = 4, 2, Which = 8, 8, Which = 16, 9)
    XTestFakeButtonEvent Dpy, b, IIf(IsDown, 1, 0), 0: XSync Dpy, 0
    #Else
    Dim f As Long
    f = Switch(Which = 1, 2, Which = 2, 8, Which = 4, 32, Which >= 8, 128)
    If Not IsDown Then f = f * 2
    mouse_event f, 0, 0, IIf(Which >= 8, Which \ 8, 0), 0
    #End If
    Pause 60
End Sub

Public Sub ClickAt(ByVal Which As Long, ByVal X As Long, ByVal Y As Long)
    MouseTo X, Y
    Press Which, True
    Press Which, False
End Sub

Public Sub KeyDown(ByVal Vk As Long, ByVal IsDown As Boolean)
    #If Linux Then
    Dim s As Long
    If Dpy = 0 Then Dpy = XOpenDisplay(0)
    Select Case Vk
    Case 65 To 90: s = Vk + 32
    Case 112 To 123: s = &HFFBE& + Vk - 112
    Case 13, 27: s = &HFF00& + Vk
    Case 16: s = &HFFE1&
    Case 17: s = &HFFE3&
    Case 18: s = &HFFE9&
    Case 34: s = &HFF56&
    Case 37 To 40: s = &HFF51& + Vk - 37
    Case 93: s = &HFF67&
    Case 166: s = &H1008FF26&
    Case 168: s = &H1008FF73&
    End Select
    XTestFakeKeyEvent Dpy, XKeysymToKeycode(Dpy, s), IIf(IsDown, 1, 0), 0: XSync Dpy, 0
    #Else
    keybd_event Vk, MapVirtualKeyW(Vk, 0), IIf(IsDown, 0, 2) Or IIf(Vk = 34 Or Vk = 93 Or (Vk >= 37 And Vk <= 40), 1, 0), 0
    #End If
    Pause 40
End Sub

' With: 16 Shift, 17 Ctrl, 18 Alt, 0 none.
Public Sub KeyPress(ByVal Vk As Long, Optional ByVal With1 As Long)
    If With1 <> 0 Then KeyDown With1, True
    KeyDown Vk, True
    KeyDown Vk, False
    If With1 <> 0 Then KeyDown With1, False
    Pause 60
End Sub
