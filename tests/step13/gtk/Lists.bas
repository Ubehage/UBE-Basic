Attribute VB_Name = "Lists"
' List and combo boxes of GTK. Lists.exe writes what happens to lists.txt (expected-lists.txt); "show" stays open for a picture, "open" with a list
' that is open.
Option Explicit

#If Win32 Then
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
#End If

#If Win32 Then
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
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

Private Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Pause 0.3
End Sub

' (The keys would go to another program.)
Private Function IsFront() As Boolean
    Dim i As Long
    For i = 1 To 4
#If Win32 Then
        If GetForegroundWindow() = GLists.hWnd Then IsFront = True: Exit Function
#Else
        If GLists.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Lists of GTK"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

Private Sub Try(ByVal What As String)
    Tell What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

Private Sub Fill()
    Dim c As Variant, t As Variant
    For Each c In Array(GLists.List1, GLists.List2, GLists.List3, GLists.List4, GLists.List5, GLists.Combo1, GLists.Combo2, GLists.Combo3)
        For Each t In Array("Pear", "apple", "Fig", "Orange", "banana", "Cherry", "Grape", "Kiwi", "Lemon", "Mango", "Nut", "Quince")
            c.AddItem t
        Next
    Next
End Sub

' The mouse goes away: an open list of GTK chooses what is below it.
Private Sub MouseAway()
#If Win32 Then
    SetCursorPos 900, 600
#Else
    Dim d As LongPtr
    d = XOpenDisplay(0)
    XTestFakeMotionEvent d, -1, 900, 600, 0
    XCloseDisplay d
#End If
End Sub

Sub Main()
    MouseAway
    If Command$ = "show" Or Command$ = "open" Or Command$ = "open2" Then
        Fill
        GLists.List1.ListIndex = 2
        GLists.List2.Selected(1) = True
        GLists.List2.Selected(3) = True
        GLists.List3.Selected(0) = True
        GLists.List3.Selected(2) = True
        GLists.Combo2.ListIndex = 4
        GLists.Show
        If Command$ <> "show" Then
            Pause 0.7
            If Command$ = "open" Then GLists.Combo1.SetFocus Else GLists.Combo2.SetFocus
            If IsFront() Then SendKeys IIf(Command$ = "open", "{F4}", " "), True
        End If
        Exit Sub
    End If
    mFile = FreeFile
    Open "lists.txt" For Output As #mFile
    Rest
    Close #mFile
End Sub

Private Sub Items(ByVal L As Object)
    Dim s As String, i As Long
    For i = 0 To L.ListCount - 1
        s = s & L.List(i) & ","
    Next
    Tell s
End Sub

Private Sub Rest()
    Dim i As Long, t As Double, big As GtkListBox
    Fill
    Tell "-- items"
    Items GLists.List1
    Items GLists.List3
    With GLists.List1
        .AddItem "Second", 1
        Tell .NewIndex & " " & .ListCount & " " & .List(1) & .List(2)
        .ItemData(1) = 77
        .RemoveItem 0
        Tell .ItemData(0) & " " & .ListIndex & " " & .NewIndex
        .ListIndex = 3
        .List(3) = "Changed"
        Tell .ListIndex & " " & .Text
        .RemoveItem 1
        Tell .ListIndex & " " & .Text
        .RemoveItem 2
        Tell .ListIndex & " [" & .Text & "]"
        .Text = "kiwi"
    End With
    GLists.List3.AddItem "Date"
    Tell GLists.List3.NewIndex & " " & GLists.List3.List(4)
    On Error Resume Next
    GLists.List1.RemoveItem 99
    Try "RemoveItem"
    GLists.List1.ListIndex = 99
    Try "ListIndex"
    GLists.List1.ItemData(99) = 1
    Try "ItemData"
    GLists.Combo2.Text = "none of them"
    Try "Text"
    i = GLists.Combo2.SelStart
    Try "SelStart"
    On Error GoTo 0
    Tell "-- by code"
    GLists.List2.Selected(1) = True
    GLists.List2.Selected(3) = True
    GLists.List2.Selected(1) = False
    Tell GLists.List2.SelCount & " " & GLists.List2.Selected(3)
    GLists.List3.Selected(2) = True
    GLists.Combo1.Text = "own"
    GLists.Combo1.ListIndex = 2
    GLists.Combo2.ListIndex = 1
    GLists.Combo2.Text = "mango"
    GLists.Show
    Pause 0.8
    If Not IsFront() Then Tell "The form is not the active window: no keys are sent": Unload GLists: Exit Sub
    Tell "-- keys"
    Tell GLists.ActiveControl.Name
    Keys "{DOWN}"
    Keys "m"
    GLists.List1.TopIndex = 3
    Pause 0.3
    Tell "Top " & GLists.List1.TopIndex & " " & (GLists.Scrolls > 0)
    Keys "{TAB}"
    Tell GLists.ActiveControl.Name & " " & GLists.List2.ListIndex
    Keys "{DOWN}"
    Keys " "
    Keys "{TAB}"
    Tell GLists.ActiveControl.Name
    Keys "{HOME}"
    Keys " "
    Keys "{TAB}"
    Keys "{HOME}"
    Keys "+{DOWN}"
    Keys "{TAB}"
    Tell GLists.ActiveControl.Name
    Keys "x"
    Keys "{DOWN}"
    Keys "{F4}"
    Keys "{ESC}"
    GLists.Combo2.SetFocus
    Keys "{DOWN}"
    Keys "p"
    GLists.Combo3.SetFocus
    Keys "{DOWN}"
    Tell GLists.Combo3.SelStart & " " & GLists.Combo3.SelLength
    GLists.Combo2.SetFocus
    Keys " "
    Keys "{ENTER}"
    Tell "-- columns"
    With GLists.List5
        Tell .Columns & " " & .IntegralHeight & " " & GLists.List4.Columns & " " & GLists.List4.IntegralHeight
        .SetFocus
        .ListIndex = 0
        Keys "{DOWN}"
        Tell .ListIndex
        Keys "{RIGHT}"
        i = .ListIndex - 1
        Tell (i > 1) & " " & .TopIndex
        .ListIndex = 11
        Pause 0.3
        Tell (.TopIndex > 0) & " " & (.TopIndex Mod i) & " " & (.TopIndex <= 11)
        .TopIndex = 0
        Pause 0.3
        Tell .TopIndex
        .Columns = 3
        Pause 0.3
        Tell .Columns & " " & .ListIndex
        On Error Resume Next
        .Columns = 0
        Try "Columns"
        GLists.List4.Columns = 2
        Try "Columns"
        On Error GoTo 0
    End With
    Tell "-- many"
    t = Timer
    Set big = GLists.List4
    big.Clear
    For i = 1 To 20000
        big.AddItem "Item " & i
    Next
    Tell big.ListCount & " " & (Timer - t < 5)
    Open "liststime.txt" For Output As #9
    Print #9, "20000 items: " & Format$(Timer - t, "0.000") & " s"
    Close #9
    big.ListIndex = 15000
    Pause 0.3
    Tell big.ListIndex & " " & (big.TopIndex > 14900) & " " & big.Selected(0)
    GLists.List1.ListIndex = -1
    Tell GLists.List1.ListIndex & " [" & GLists.List1.Text & "]"
    Unload GLists
    Tell "Forms " & Forms.Count
End Sub
