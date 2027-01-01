Attribute VB_Name = "Bound"
' Controls of GTK that show the fields of records, and VB's drag and drop between them (the test moves the real mouse). Bound.exe writes bound.txt
' (expected-bound.txt); "show" stays open for a picture.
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
    If Text Like "* DragOver * 2" Then Exit Sub                             ' (how many moves there are over a control, or none, is by chance)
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
        If GetForegroundWindow() = GBound.hWnd Then IsFront = True: Exit Function
#Else
        If GBound.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Fields, and dragging"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

' X and Y in twips on the form.
Private Sub MoveTo(ByVal X As Long, ByVal Y As Long)
    Dim p(0 To 1) As Long
    p(0) = X / 15: p(1) = Y / 15
#If Win32 Then
    ClientToScreen GBound.hWnd, p(0)
    SetCursorPos p(0), p(1)
#Else
    Dim c As LongPtr
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTranslateCoordinates mDpy, GBound.hWnd, XDefaultRootWindow(mDpy), p(0), p(1), p(0), p(1), c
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

Private Sub Try(ByVal What As String)
    Tell What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

Private Function All() As String
    With GBound
        All = .Text1.Text & "/" & .Points(0).Text & "/" & .Check1.Value & "/" & .Label1.Caption & "/" & .Combo1.Text & "/" & .List1.ListIndex
    End With
End Function

Private Sub Join(ByVal p As People)
    With GBound
        .List1.AddItem "Adam": .List1.AddItem "Bob"
        .Text1.DataMember = "Men": .Points(0).DataMember = "Men": .Check1.DataMember = "Men"
        .Label1.DataMember = "Men": .Combo1.DataMember = "Men": .List1.DataMember = "Men"
        Set .Text1.DataSource = p: Set .Points(0).DataSource = p: Set .Check1.DataSource = p
        Set .Label1.DataSource = p: Set .Combo1.DataSource = p: Set .List1.DataSource = p
    End With
End Sub

Sub Main()
    Dim p As New People
    If Command$ = "show" Then
        GBound.Show
        Join p
        Exit Sub
    End If
    mFile = FreeFile
    Open "bound.txt" For Output As #mFile
    GBound.Show
    Pause 0.8
    If IsFront() Then Fields p: Drags Else Tell "The form is not the active window"
    Unload GBound
    Tell "Forms " & Forms.Count
    Close #mFile
End Sub

Private Sub Fields(ByVal p As People)
    With GBound
    Tell "-- fields"
    Join p
    Tell All()
    p.GoTo1 2
    Tell All()
    p.GoTo1 1
    .Text1.Text = "Alan"
    Tell p.Men.Fields("Name").Value & " " & .Text1.DataChanged & " " & .Label1.Caption
    .Text1.SetFocus
    SendKeys "{END}x", True
    Pause 0.4
    Tell p.Men.Fields("Name").Value
    .Check1.Value = 0
    Tell TypeName(p.Men.Fields("Active").Value) & " " & CStr(p.Men.Fields("Active").Value)
    Load .Points(1)
    Tell .Points(1).Text & " " & .Points(1).DataField
    .Points(0).Text = "8"
    p.GoTo1 2
    Tell .Points(1).Text
    p.GoTo1 1
    Tell .Points(1).Text
    Unload .Points(1)
    .Points(0).DataFormat.Format = "0.00"
    p.GoTo1 2
    Tell Replace(.Points(0).Text, ",", ".")
    .Text1.DataMember = "Women"
    Tell .Text1.Text
    On Error Resume Next
    Set .Text1.DataSource = New Collection
    Try "DataSource"
    .Text1.DataField = "Nix"
    Try "DataField"
    Set .Text1.DataSource = Nothing
    Tell (.Text1.DataSource Is Nothing) & " " & .Text1.Text
    End With
End Sub

Private Sub Drags()
    Tell "-- DragMode 1"
    MoveTo 6000, 500
    Button 1, True
    MoveTo 6000, 1000
    MoveTo 6000, 1800
    Button 1, False
    Pause 0.2
    Tell "-- Drag in MouseDown"
    MoveTo 6000, 1800
    Button 1, True
    MoveTo 6000, 3000
    Button 1, False
    Pause 0.2
    Tell "-- given up"
    MoveTo 6000, 1800
    Button 1, True
    MoveTo 6000, 3000
    GBound.Picture1.Drag 0
    Button 1, False
    GBound.Command1.DragMode = 0
    MoveTo 6000, 500
    Button 1, True
    Button 1, False
    Pause 0.3
End Sub
