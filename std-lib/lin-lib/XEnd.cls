VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XEnd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A thread's connection to the X server: closed when the thread ends (XServer.mEnd).
Option Explicit

Private Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XCloseIM Lib "libX11.so.6" (ByVal Im As LongPtr) As Long
Private Declare Function CClose Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long

Public Dpy As LongLong
Public Im As LongLong
Public WakeFd As Long
Public TouchFd As Long           ' Fingers' connection + 1, 0 for none
Public DotsFd As Long            ' and XPointers'

Private Sub Class_Terminate()
    XServer.TopsGone Dpy
    If ProjectCarried Then
        XLib.XTurn True
        If Im <> 0 Then XCloseIM Im
        XCloseDisplay Dpy
        XLib.XTurn False
    Else
        If Im <> 0 Then XCloseIM Im
        XCloseDisplay Dpy
    End If
    WakerGone WakeFd
    CClose WakeFd
    If TouchFd <> 0 Then CClose TouchFd - 1
    If DotsFd <> 0 Then CClose DotsFd - 1
End Sub
