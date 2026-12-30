Attribute VB_Name = "Menus"
' Menus of GTK, by keys and by code. Menus.exe writes menus.txt (expected-menus.txt); "show", "open", "sub" and "popup" stay open for a picture.
Option Explicit

#If Win32 Then
Private Declare Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
#Else
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XCloseDisplay Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XWarpPointer Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal From As LongPtr, ByVal Into As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByVal W As Long, ByVal H As Long, ByVal ToX As Long, ByVal ToY As Long) As Long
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
        If GetForegroundWindow() = GMenus.hWnd Then IsFront = True: Exit Function
#Else
        If GMenus.IsActive Then IsFront = True: Exit Function
#End If
        On Error Resume Next
        AppActivate "Menus of GTK"
        On Error GoTo 0
        Pause 0.5
    Next
End Function

Private Sub Keys(ByVal Text As String)
    SendKeys Text, True
    Pause 0.4
End Sub

Private Sub Try(ByVal What As String)
    Tell What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

' (On an item it would open the menu of that.)
Private Sub MouseAway()
#If Win32 Then
    SetCursorPos 900, 500
#Else
    Dim d As LongPtr
    d = XOpenDisplay(0)
    XWarpPointer d, 0, XDefaultRootWindow(d), 0, 0, 0, 0, 900, 500
    XCloseDisplay d
#End If
End Sub

Sub Main()
    MouseAway
    If Command$ <> "" Then
        GMenus.Show
        Load GMenus.mnuRecent(1)
        GMenus.mnuRecent(1).Caption = "File &2 with a longer name"
        Pause 0.8
        If Command$ = "show" Then Exit Sub
        If Not IsFront() Then Exit Sub
        If Command$ = "open" Then Keys "%f"
        If Command$ = "sub" Then Keys "%v": Keys "s"
        If Command$ = "popup" Then GMenus.PopupMenu GMenus.mnuPopup, 0, 3000, 1200, GMenus.mnuPaste
        Exit Sub
    End If
    mFile = FreeFile
    Open "menus.txt" For Output As #mFile
    GMenus.Show
    Pause 0.8
    If IsFront() Then Rest Else Tell "The form is not the active window"
    Unload GMenus
    Tell "Forms " & Forms.Count
    Close #mFile
End Sub

Private Sub Rest()
    Dim c As Object, n As Long
    With GMenus
    Tell .ScaleWidth & " " & .ScaleHeight & " " & (.Height > .ScaleHeight + 600)
    For Each c In .Controls
        If TypeOf c Is GtkMenu Then n = n + 1
    Next
    Tell n & " " & TypeName(.mnuNew) & " " & .mnuNew.Parent.Name & " " & .mnuNew.Shortcut & " " & .mnuBig.Shortcut
    Tell "-- by keys"
    Keys "%f"
    Keys "n"
    Tell .ActiveControl.Name
    Keys "%f"
    Keys "x"
    Keys "%v"
    Keys "b"
    Keys "%v"
    Keys "s"
    Keys "b"
    Keys "%f"
    Keys "{ESC}"
    Keys "{ESC}"
    Keys "z"
    Tell .Text1.Text
    Tell "-- shortcuts"
    Keys "^n"
    Keys "{F5}"
    Keys "+^{F2}"
    .mnuView.Enabled = False
    Keys "+^{F2}"
    .mnuView.Enabled = True
    .mnuNew.Enabled = False
    Keys "^n"
    .mnuNew.Enabled = True
    Tell "-- by code"
    Load .mnuRecent(1)
    .mnuRecent(1).Caption = "File &2"
    Tell .mnuRecent(1).Visible & " " & .mnuRecent(1).Shortcut & " " & .mnuRecent.Count
    Keys "%f"
    Keys "2"
    Unload .mnuRecent(1)
    Tell .mnuRecent.Count
    .mnuView.Visible = False
    .mnuFile.Visible = False
    Pause 0.3
    .mnuFile.Visible = True
    Pause 0.3
    .mnuView.Visible = True
    Pause 0.3
    Tell "-- popup"
    Later "{DOWN}{ENTER}"
    .PopupMenu .mnuPopup, vbPopupMenuCenterAlign, 3000, 1500
    Tell "chosen"
    Later "{ESC}"
    .PopupMenu .mnuPopup
    Tell "not chosen"
    On Error Resume Next
    .mnuFile.Checked = True
    Try "Checked"
    .mnuView.Shortcut = 5
    Try "Shortcut"
    .mnuFile.Caption = "-"
    Try "Caption"
    .PopupMenu .mnuNew
    Try "PopupMenu"
    .PopupMenu .Text1
    Try "Text1"
    Unload .mnuRecent(0)
    Try "Unload"
    End With
End Sub

Private mText As String

' Types into the open menu in a moment.
Private Sub Later(ByVal Text As String)
    mText = Text
    CallNew Typist
End Sub

Private Sub Typist()
    Dim t As Double
    t = Timer
    Do While Timer < t + 0.8: Loop
    SendKeys mText, True
End Sub
