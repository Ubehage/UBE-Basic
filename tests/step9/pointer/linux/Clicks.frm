VERSION 5.00
Begin VB.Form Clicks
   Caption         =   "Clicks"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4500
   ScaleHeight     =   3000
   ScaleWidth      =   4500
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "Clicks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Two clicks count as a double click by the time between them, not by when the program comes to see them (README.md).
Option Explicit
Private Declare PtrSafe Function XOpenDisplay Lib "libX11.so.6" (ByVal n As LongPtr) As LongPtr
Private Declare PtrSafe Function XSync Lib "libX11.so.6" (ByVal d As LongPtr, ByVal n As Long) As Long
Private Declare PtrSafe Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal s As Long, ByVal x As Long, ByVal y As Long, ByVal t As LongPtr) As Long
Private Declare PtrSafe Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal d As LongPtr, ByVal b As Long, ByVal p As Long, ByVal t As LongPtr) As Long
Private Declare PtrSafe Function usleep Lib "libc.so.6" (ByVal n As Long) As Long
Private mDisplay As LongPtr, mSeen As String, mBusy As Long, mGap As Long

Public Sub Measure()
    Dim f As Integer
    Show
    Pause 1
    mDisplay = XOpenDisplay(0)
    XTestFakeMotionEvent mDisplay, -1, (Left + Width / 2) / Screen.TwipsPerPixelX, (Top + Height / 2) / Screen.TwipsPerPixelY, 0
    XSync mDisplay, 0
    Pause 0.5
    f = FreeFile
    Open App.Path & "/clicks.txt" For Output As #f
    Print #f, "0.1 s between them, the program is ready: " & Two(100, 0)
    Print #f, "0.1 s between them, the first one keeps the program busy for 0.8 s: " & Two(100, 800)
    Print #f, "0.8 s between them, the program is ready: " & Two(800, 0)
    Print #f, "0.8 s between them, the program sees both at once: " & Two(800, -1)
    Close #f
    Unload Me
End Sub

' Busy: milliseconds that MouseDown takes; -1: the program does nothing until both clicks are made
Private Function Two(ByVal Between As Long, ByVal Busy As Long) As String
    mSeen = "": mBusy = IIf(Busy > 0, Busy, 0)
    mGap = Between
    Click1
    If Busy = 0 Then Pause Between / 1000
    If Busy < 0 Then usleep Between * 1000
    If Busy <= 0 Then Click1
    Pause 1.5
    Two = Trim$(mSeen)
End Function

Private Sub Click1()
    XTestFakeButtonEvent mDisplay, 1, 1, 0
    XTestFakeButtonEvent mDisplay, 1, 0, 0
    XSync mDisplay, 0
End Sub

Private Sub Pause(ByVal Seconds As Single)
    Dim t As Single
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
        usleep 5000
    Loop
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    mSeen = mSeen & " Down"
    If mBusy > 0 Then
        k = mBusy: mBusy = 0
        usleep mGap * 1000
        Click1                              ' the second click, while this one still runs
        usleep (k - mGap) * 1000
    End If
End Sub

Private Sub Form_DblClick()
    mSeen = mSeen & " DblClick"
End Sub
