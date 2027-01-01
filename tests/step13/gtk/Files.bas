Attribute VB_Name = "Files"
' Drives, folders and files, shapes and lines of GTK. Files.exe writes files.txt (expected-files.txt) and works in a folder gtkfiles, which it makes and removes;
' "show" stays open for a picture.
Option Explicit

#If Win32 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, P As Any) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XFlush Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XTranslateCoordinates Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByRef OutX As Long, ByRef OutY As Long, ByRef Child As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Button As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private mDpy As LongPtr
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
        If GetForegroundWindow() = GFiles.hWnd Then IsFront = True: Exit Function
#Else
        If GFiles.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Files, shapes and lines"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

' X and Y in twips on the form.
Private Sub MoveTo(ByVal X As Long, ByVal Y As Long)
    Dim p(0 To 1) As Long
    p(0) = X / 15: p(1) = Y / 15
#If Win32 Then
    ClientToScreen GFiles.hWnd, p(0)
    SetCursorPos p(0), p(1)
#Else
    Dim c As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTranslateCoordinates mDpy, GFiles.hWnd, XDefaultRootWindow(mDpy), p(0), p(1), p(0), p(1), c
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

Private Sub Press(ByVal X As Long, ByVal Y As Long)
    MoveTo X, Y
    Button 1, True
    Button 1, False
End Sub

Private Sub PressTwice(ByVal X As Long, ByVal Y As Long)
    Press X, Y
    Button 1, True
    Button 1, False
End Sub

Private Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Pause 0.3
End Sub

Private Sub Try(ByVal What As String)
    Tell What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

Private Function Mark() As String
    Mark = IIf(InStr(CurDir$, "\") > 0, "\", "/")
End Function

' A path from the test's folder on.
Public Function Short(ByVal Path As String) As String
    Dim i As Long
    i = InStr(Path, "gtkfiles")
    If i > 0 Then Short = Replace(Mid$(Path, i), "\", "/") Else Short = "?"
End Function

Private Sub NewFile(ByVal Name As String)
    Dim f As Integer
    f = FreeFile
    Open "gtkfiles" & Mark() & Name For Output As #f
    Close #f
End Sub

Private Sub MakeFiles()
    Dim n As Variant
    On Error Resume Next
    MkDir "gtkfiles"
    For Each n In Array("Alpha", "Beta", "Gamma"): MkDir "gtkfiles" & Mark() & n: Next
    MkDir "gtkfiles" & Mark() & "Alpha" & Mark() & "Inner"
    For Each n In Array("one.txt", "two.txt", "three.dat", "Alpha" & Mark() & "deep.txt"): NewFile n: Next
End Sub

Private Sub DropFiles()
    Dim n As Variant
    On Error Resume Next
    For Each n In Array("one.txt", "two.txt", "three.dat", "Alpha" & Mark() & "deep.txt"): Kill "gtkfiles" & Mark() & n: Next
    RmDir "gtkfiles" & Mark() & "Alpha" & Mark() & "Inner"
    For Each n In Array("Alpha", "Beta", "Gamma"): RmDir "gtkfiles" & Mark() & n: Next
    RmDir "gtkfiles"
End Sub

Sub Main()
    If Command$ = "show" Then
        MakeFiles
        GFiles.Dir1.Path = CurDir$ & Mark() & "gtkfiles"
        GFiles.File1.Path = GFiles.Dir1.Path
        GFiles.Show
        Exit Sub
    End If
    mFile = FreeFile
    Open "files.txt" For Output As #mFile
    MakeFiles
    GFiles.Show
    Pause 0.8
    If IsFront() Then Rest Else Tell "The form is not the active window"
    Unload GFiles
    DropFiles
    Tell "Forms " & Forms.Count
    Close #mFile
End Sub

Private Sub Rest()
    Dim i As Long, d As String
    With GFiles
    Tell "-- at the start"
    Tell (.Drive1.ListCount > 0) & " " & (.Drive1.ListIndex >= 0) & " " & (.Drive1.Drive <> "")
    Tell (.Dir1.Path = CurDir$) & " " & .Dir1.ListIndex & " " & (.File1.Path = CurDir$) & " " & .File1.Pattern
    Tell "-- Path"
    d = CurDir$ & Mark() & "gtkfiles"
    .Dir1.Path = d
    Tell .Dir1.ListCount & " " & .Dir1.ListIndex & " " & Short(.Dir1.List(-1)) & " " & Short(.Dir1.List(1))
    For i = 0 To .File1.ListCount - 1: Tell .File1.List(i): Next
    .File1.Pattern = "*.txt"
    .File1.Pattern = "*.*"
    Tell "-- keys"
    .Dir1.SetFocus
    Pause 0.4
    Keys "{DOWN}"
    Keys "g"
    Keys "{UP}"
    Tell "-- the mouse"
    ' (the list is so low that the first folder can be its first row)
    .Dir1.Height = 700
    Pause 0.3
    .Dir1.TopIndex = 0
    Pause 0.5
    PressTwice 1500, 1000
    Pause 0.6
    Tell Short(.Dir1.Path) & " " & .Dir1.ListCount & " " & .File1.ListCount
    .Dir1.Height = 2400
    .Dir1.Path = d
    Tell .Dir1.ListCount & " " & .Dir1.ListIndex
    Pause 0.6
    Press 4000, 380
    Pause 1
    PressTwice 4000, 380
    Pause 0.4
    Tell .File1.ListIndex & " " & .File1.Selected(0) & " " & .File1.Selected(1)
    Press 6400, 2450
    Tell "-- by code"
    .File1.FileName = d & Mark() & "Alpha" & Mark() & "*.txt"
    .File1.Selected(0) = True
    .File1.Normal = False: .File1.Archive = False
    .File1.Archive = True: .File1.Normal = True
    .Shape1(2).Shape = 3
    .Line1.X1 = .Line1.X1 + 100
    Tell .Shape1(2).Shape & " " & .Shape1(2).Left & " " & .Line1.X1 & " " & .Line1 & " " & .Shape1.Count
    Load .Shape1(6)
    .Shape1(6).Move 6240, 1800, 300, 300
    .Shape1(6).Visible = True
    Tell .Shape1(6).FillStyle & " " & .Shape1(6).Width
    Pause 0.3
    Unload .Shape1(6)
    On Error Resume Next
    .Shape1(0).Shape = 6
    Try "Shape"
    .Line1.BorderWidth = 0
    Try "BorderWidth"
    .Line1.DrawMode = 17
    Try "DrawMode"
    .Dir1.Path = d & Mark() & "none"
    Try "Path"
    .Drive1.Drive = ""
    Try "Drive"
    .File1.Pattern = "*.a;;*.b"
    Try "Pattern"
    .Dir1.ListIndex = 100
    Try "ListIndex"
    .File1.FileName = "nofile.xyz"
    Try "FileName"
    End With
End Sub
