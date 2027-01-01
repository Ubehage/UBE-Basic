Attribute VB_Name = "Faces"
' Pictures on buttons of GTK, and pointers of the program's own. Faces.exe writes faces.txt (expected-faces.txt); "show" stays open, "down" with a button pressed.
Option Explicit

#If Win32 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, P As Any) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function GetCursorInfo Lib "user32" (Info As Any) As Long
Private Declare Function GetIconInfo Lib "user32" (ByVal Icon As LongPtr, Info As Any) As Long
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XTranslateCoordinates Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByRef OutX As Long, ByRef OutY As Long, ByRef Child As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Button As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private mDpy As LongPtr
Private Declare Function XFixesGetCursorImage Lib "libXfixes.so.3" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function memcpy Lib "libc.so.6" (Into As Any, ByVal From As LongPtr, ByVal N As LongPtr) As LongPtr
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
        If GetForegroundWindow() = GFaces.hWnd Then IsFront = True: Exit Function
#Else
        If GFaces.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Faces of GTK"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

' X and Y in twips on the form.
Private Sub MoveTo(ByVal X As Long, ByVal Y As Long)
    Dim p(0 To 1) As Long
    p(0) = X / 15: p(1) = Y / 15
#If Win32 Then
    ClientToScreen GFaces.hWnd, p(0)
    SetCursorPos p(0), p(1)
#Else
    Dim c As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTranslateCoordinates mDpy, GFaces.hWnd, XDefaultRootWindow(mDpy), p(0), p(1), p(0), p(1), c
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

' The place in the pointer that points, of the pointer that is on the screen.
Private Function Spot() As String
#If Win32 Then
    Dim c(0 To 2) As LongPtr, i(0 To 7) As Long
    c(0) = 24
    GetCursorInfo c(0)
    GetIconInfo c(1), i(0)
    Spot = i(1) & " " & i(2)
#Else
    Dim p As LongPtr, n(0 To 5) As Integer
    p = XFixesGetCursorImage(mDpy)
    memcpy n(0), p, 12
    Spot = n(4) & " " & n(5)
#End If
End Function

' picture.ico as a pointer that points with 3, 5.
Private Sub MakePointer()
    Dim b() As Byte
    Open "picture.ico" For Binary As #8
    ReDim b(0 To LOF(8) - 1)
    Get #8, , b
    Close #8
    b(2) = 2: b(10) = 3: b(11) = 0: b(12) = 5: b(13) = 0
    If Dir$("pointer.cur") <> "" Then Kill "pointer.cur"
    Open "pointer.cur" For Binary As #8
    Put #8, , b
    Close #8
End Sub

Private Sub Try(ByVal What As String)
    Tell What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

' A disk on gray.
Private Function Disk(ByVal Box As GtkPictureBox, ByVal Color As Long) As StdPicture
    With Box
        .BackColor = &HC0C0C0
        .Cls
        .FillStyle = 0
        .FillColor = Color
        Box.Circle (240, 240), 200, Color
        Set Disk = .Image
    End With
End Function

Private Sub Fill()
    Dim c As Object, i As StdPicture, r As StdPicture, g As StdPicture
    Set i = LoadPicture("picture.ico")
    Set r = Disk(GFaces.Picture1, vbRed)
    Set g = Disk(GFaces.Picture2, vbGreen)
    With GFaces
    Set .Command1.Picture = i
    Set .Command2.Picture = r
    Set .Command2.DownPicture = g
    Set .Command3.Picture = r
    .Command3.UseMaskColor = True
    Set .Command4.Picture = i
    Set .Command5.Picture = r
    Set .Command5.DisabledPicture = g
    Set .Command6.Picture = i
    Set .Check1.Picture = r
    Set .Check1.DownPicture = g
    Set .Check2.Picture = r
    Set .Check2.DownPicture = g
    Set .Option1.Picture = i
    Set .Option2.Picture = i
    Set .Plain.Picture = i
    End With
End Sub

Sub Main()
    MakePointer
    Fill
    GFaces.Show
    If Command$ = "show" Then Exit Sub
    Pause 0.8
    If Command$ = "down" Then
        If IsFront() Then MoveTo GFaces.Command2.Left + 180, GFaces.Command2.Top + 180: Button 1, True: Pause 3: Button 1, False
        Exit Sub
    End If
    mFile = FreeFile
    Open "faces.txt" For Output As #mFile
    If IsFront() Then Rest Else Tell "The form is not the active window"
    Unload GFaces
    Tell "Forms " & Forms.Count
    Close #mFile
End Sub

Private Sub Rest()
    With GFaces
    Tell .Command1.Style & " " & .Plain.Style & " " & .Command1.Picture.Type & " " & .Command2.DownPicture.Type & " " & .Command1.DownPicture.Type
    Tell Hex$(.Command1.MaskColor) & " " & .Command1.UseMaskColor & " " & .Command3.UseMaskColor
    MoveTo .Command2.Left + 180, .Command2.Top + 180
    Button 1, True
    Button 1, False
    MoveTo .Check1.Left + 180, .Check1.Top + 180
    Button 1, True
    Button 1, False
    Tell "-- pointers"
    Set .Command1.MouseIcon = LoadPicture("picture.ico")
    Set .Command2.MouseIcon = LoadPicture("pointer.cur")
    .Command1.MousePointer = 99
    .Command2.MousePointer = 99
    MoveTo .Command1.Left + 180, .Command1.Top + 180
    Pause 0.2
    Tell Spot()
    MoveTo .Command2.Left + 180, .Command2.Top + 180
    Pause 0.2
    Tell Spot()
    Set Screen.MouseIcon = LoadPicture("picture.ico")
    Screen.MousePointer = 99
    MoveTo .Command2.Left + 210, .Command2.Top + 180
    Pause 0.2
    Tell Spot()
    Screen.MousePointer = 0
    MoveTo .Command2.Left + 180, .Command2.Top + 180
    Pause 0.2
    Tell Spot()
    Set .Command2.MouseIcon = Nothing
    MoveTo .Command2.Left + 210, .Command2.Top + 180
    Pause 0.2
    Tell (Spot() = "3 5") & " " & .Command2.MousePointer & " " & .Command2.MouseIcon.Type
    On Error Resume Next
    .Command2.MousePointer = 16
    Try "MousePointer"
    Set .Command2.MouseIcon = .Command2.Picture
    Try "MouseIcon"
    .Command2.MaskColor = -5
    Try "MaskColor"
    Set .Command2.Picture = Nothing
    Try "Picture"
    Tell .Command2.Picture.Type
    End With
End Sub
