Attribute VB_Name = "Main"
Option Explicit
' The box of a CheckBox is there with each value, flat and 3D, and stays there after everything that makes the system draw it again.
' The pixels are read from the screen. It writes results.txt. "show" on the command line leaves the window open.
#If Win32 Then
Private Declare Function GetDC Lib "user32" (ByVal Wnd As LongPtr) As LongPtr
Private Declare Function ReleaseDC Lib "user32" (ByVal Wnd As LongPtr, ByVal Dc As LongPtr) As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal Dc As LongPtr, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function PostMessageW Lib "user32" (ByVal Wnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal Wnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal How As Long) As Long
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XGetImage Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Wnd As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Planes As LongPtr, ByVal Kind As Long) As LongPtr
Private Declare Function XGetPixel Lib "libX11.so.6" (ByVal Image As LongPtr, ByVal X As Long, ByVal Y As Long) As LongPtr
Private Declare Function XDestroyImage Lib "libX11.so.6" (ByVal Image As LongPtr) As Long
Private mDpy As LongPtr
#End If

Sub Main()
    Dim v As Long
    Open App.Path & "/results.txt" For Output As #1
    F.Show
#If Win32 Then
    SetWindowPos F.hWnd, -1, 0, 0, 0, 0, 3
#End If
    Rest 0.7
    Say "at the start"
    Look F.Flat: Look F.FlatRight: Look F.Deep: Look F.DeepRight: Look F.FlatOff
    For v = 0 To 2
        Say "Value = " & v
        F.Flat.Value = v: F.FlatRight.Value = v: F.Deep.Value = v
        Rest 0.2
        Look F.Flat: Look F.FlatRight: Look F.Deep
    Next
    Say "Caption": F.Flat.Caption = "Flat, new": Rest 0.2: Look F.Flat
    Say "disabled": F.Flat.Enabled = False: Rest 0.2: Look F.Flat
    Say "enabled": F.Flat.Enabled = True: Rest 0.2: Look F.Flat
    Say "no focus": F.Deep.SetFocus: Rest 0.2: Look F.Flat
    Say "focus": F.Flat.SetFocus: Rest 0.2: Look F.Flat
    Say "hidden and shown": F.Flat.Visible = False: Rest 0.2: F.Flat.Visible = True: Rest 0.2: Look F.Flat
    Say "Refresh": F.Flat.Refresh: Rest 0.2: Look F.Flat
    F.Flat.SetFocus
    For v = 1 To 2
        Say "the space bar": PressSpace: Rest 0.3: Look F.Flat
    Next
    F.Flat.Value = 2: Rest 0.2: Look F.Flat
    Say "done"
    Close #1
    If Trim$(Command$) <> "show" Then Unload F
End Sub

' The space bar: straight to the box on Windows, where a program that another one started may not be the active one.
Private Sub PressSpace()
#If Win32 Then
    PostMessageW F.Flat.hWnd, &H100, 32, 1                      ' WM_KEYDOWN
    PostMessageW F.Flat.hWnd, &H101, 32, &HC0000001             ' WM_KEYUP
#Else
    SendKeys " ", True
#End If
End Sub

Public Sub Say(ByVal Text As String)
    Print #1, Text
End Sub

Private Sub Rest(ByVal Seconds As Single)
    Dim t As Single
    t = Timer
    Do While Timer - t < Seconds And Timer >= t: DoEvents: Loop
End Sub

' The frame of the box (the column of pixels at its left edge) and the mark in it: black, gray or none.
Private Sub Look(ByVal C As CheckBox)
    Dim p(0 To 12, 0 To 12) As Long, x As Long, y As Long, x0 As Long, y0 As Long, n As Long, darkest As Long, mark As String
    x0 = 0: y0 = (C.Height \ Screen.TwipsPerPixelY - 13) \ 2
    If C.Alignment = 1 Then x0 = C.Width \ Screen.TwipsPerPixelX - 13
    ReadBox C.hWnd, x0, y0, p
    For y = 2 To 10
        If p(0, y) < 175 Then n = n + 1
    Next
    darkest = 255
    For y = 3 To 9: For x = 3 To 9
        If p(x, y) < darkest Then darkest = p(x, y)
    Next x, y
    If darkest < 60 Then mark = "black" Else If darkest < 190 Then mark = "gray" Else mark = "none"
    Say "  " & C.Name & " " & C.Value & ": frame " & IIf(n = 9, "whole", "missing (" & n & ")") & ", mark " & mark
End Sub

#If Win32 Then
Private Sub ReadBox(ByVal Wnd As LongPtr, ByVal Left As Long, ByVal Top As Long, P() As Long)
    Dim dc As LongPtr, x As Long, y As Long
    dc = GetDC(Wnd)
    For y = 0 To 12: For x = 0 To 12
        P(x, y) = GetPixel(dc, Left + x, Top + y) And 255
    Next x, y
    ReleaseDC Wnd, dc
End Sub
#Else
Private Sub ReadBox(ByVal Wnd As LongPtr, ByVal Left As Long, ByVal Top As Long, P() As Long)
    Dim im As LongPtr, x As Long, y As Long
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    im = XGetImage(mDpy, Wnd, Left, Top, 13, 13, -1, 2)
    For y = 0 To 12: For x = 0 To 12
        P(x, y) = XGetPixel(im, x, y) And 255
    Next x, y
    XDestroyImage im
End Sub
#End If
