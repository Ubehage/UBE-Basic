Attribute VB_Name = "Typing"
' What keys give: characters that the program changes, dead keys, a form without a control for the keys; and Screen with forms of both sets.
' Typing.exe writes typing.txt (expected-typing.txt); "show" stays open for a picture; "wait" waits 12 seconds for real keys and writes them too.
Option Explicit

#If Win32 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, P As Any) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetCursorInfo Lib "user32" (P As Any) As Long
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XFree Lib "libX11.so.6" (ByVal P As LongPtr) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XTranslateCoordinates Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByRef OutX As Long, ByRef OutY As Long, ByRef Child As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XFixesQueryVersion Lib "libXfixes.so.3" (ByVal Dpy As LongPtr, Major As Long, Minor As Long) As Long
Private Declare Function XFixesGetCursorImage Lib "libXfixes.so.3" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memcpy" (Into As Any, ByVal From As LongPtr, ByVal Count As LongPtr)
Private mDpy As LongPtr
#End If
Private mFile As Integer

Public Sub Tell(ByVal Text As String)
    If mFile <> 0 Then Print #mFile, Text
End Sub

Public Function Codes(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        Codes = Codes & IIf(i > 1, " ", "") & AscW(Mid$(Text, i, 1))
    Next
End Function

Private Sub Pause(ByVal Seconds As Double)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds
        DoEvents
    Loop
End Sub

Private Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Pause 0.3
End Sub

Private Function IsFront(ByVal f As Object) As Boolean
    Dim i As Long
    For i = 1 To 4
#If Win32 Then
        If GetForegroundWindow() = f.hWnd Then IsFront = True: Exit Function
#Else
        If f.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate f.Caption
        On Error GoTo 0
        Pause 0.5
    Next
End Function

Private Sub MoveTo(ByVal X As Long, ByVal Y As Long)
    Dim p(0 To 1) As Long
    p(0) = X / 15: p(1) = Y / 15
#If Win32 Then
    ClientToScreen GTyping.hWnd, p(0)
    SetCursorPos p(0), p(1)
#Else
    Dim c As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0): XFixesQueryVersion mDpy, p(0), p(1): p(0) = X / 15: p(1) = Y / 15
    XTranslateCoordinates mDpy, GTyping.hWnd, XDefaultRootWindow(mDpy), p(0), p(1), p(0), p(1), c
    XTestFakeMotionEvent mDpy, -1, p(0), p(1), 0
    XFlush mDpy
#End If
    Pause 0.4
End Sub

' A number that stands for the picture of the mouse as it is now.
Private Function PointerNow() As LongPtr
#If Win32 Then
    Dim c(0 To 5) As Long, n As LongPtr
    c(0) = 24
    GetCursorInfo c(0)
    PointerNow = c(2)
#Else
    Dim p As LongPtr
    ' (its size, its hot spot and its pixels)
    Dim s(0 To 5) As Integer, d() As LongLong, i As Long, a As LongPtr
    p = XFixesGetCursorImage(mDpy)
    CopyMemory s(0), p, 12
    CopyMemory a, p + 24, 8
    ReDim d(0 To CLng(s(2)) * s(3) - 1)
    CopyMemory d(0), a, 8^ * s(2) * s(3)
    PointerNow = s(4) * 100 + s(5)
    For i = 0 To UBound(d): PointerNow = (PointerNow * 31 + (d(i) And &HFFFFFFFF^)) Mod 1000000007: Next
    XFree p
#End If
End Function

Sub Main()
    If Command$ = "show" Then
        GTyping.Text1.Text = "Text"
        GTyping.Show
        Exit Sub
    End If
    mFile = FreeFile
    Open "typing.txt" For Output As #mFile
    If Command$ = "wait" Then
        GTyping.Show
        GTyping.Text2.SetFocus
        Pause 12
        Unload GTyping
    Else
        Rest
        Tell "Forms " & Forms.Count
    End If
    Close #mFile
End Sub

Private Sub Rest()
    Dim a As LongPtr, b As LongPtr, c As LongPtr
    Tell "-- a form without a control for the keys"
    Tell CStr(Screen.ActiveForm Is Nothing)
    GBare.Show
    Pause 0.7
    If Not IsFront(GBare) Then Tell "GBare is not the active window": Unload GBare: Exit Sub
    Keys "a"
    Keys "{F2}"
    Keys "+{TAB}"
    Tell Screen.ActiveForm.Name & " " & (Screen.ActiveControl Is Nothing)
    Tell "-- Screen"
    GTyping.Show
    Tell Screen.ActiveForm.Name & " " & Screen.ActiveControl.Name
    Pause 0.7
    If Not IsFront(GTyping) Then Tell "GTyping is not the active window": Unload GTyping: Unload GBare: Exit Sub
    FOwn.Show
    Tell Screen.ActiveForm.Name & " " & Screen.ActiveControl.Name
    Pause 0.7
    Tell Screen.ActiveForm.Name
    Unload FOwn
    Unload GBare
    Pause 0.5
    If Not IsFront(GTyping) Then Tell "GTyping is not the active window any more": Unload GTyping: Exit Sub
    Tell Screen.ActiveForm.Name & " " & (Screen.ActiveForm Is GTyping) & " " & TypeName(Screen.ActiveControl)
    Tell "-- characters that the program changes"
    Keys "a"
    Keys "1"
    Keys "{BACKSPACE}"
    GTyping.Text1.SelStart = 0: GTyping.Text1.SelLength = 1
    Keys "b"
    Keys "{TAB}"
    Keys "a"
    Keys "1"
    Keys "b"
    Tell GTyping.Combo1.Text & " " & GTyping.Combo1.SelStart
    Keys "{TAB}"
    Keys "c"
    Keys "{ENTER}"
    Tell "-- Screen.MousePointer"
    MoveTo 1200, 450
    a = PointerNow()
    MoveTo 4500, 3000
    b = PointerNow()
    Tell CStr(a <> b)
    Screen.MousePointer = vbCrosshair
    Pause 0.4
    c = PointerNow()
    MoveTo 1200, 450
    Tell (c <> b) & " " & (c = PointerNow()) & " " & Screen.MousePointer & " " & GTyping.MousePointer
    Screen.MousePointer = vbDefault
    Pause 0.4
    Tell CStr(a = PointerNow())
    GTyping.Text1.MousePointer = vbCrosshair
    Pause 0.4
    Tell CStr(c = PointerNow())
    Unload GTyping
    Tell CStr(Screen.ActiveForm Is Nothing)
End Sub
