Attribute VB_Name = "Api"
Option Explicit
#If Win64 Then
Private Declare Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As LongPtr, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hwnd As LongPtr, lpPoint As Any) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal flags As Long, ByVal dx As Long, ByVal dy As Long, ByVal data As Long, ByVal extra As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal vk As Byte, ByVal scan As Byte, ByVal flags As Long, ByVal extra As LongPtr)
Private Declare Function GetMenu Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare Function GetWindowLongA Lib "user32" (ByVal hwnd As LongPtr, ByVal n As Long) As Long
Private Declare Function GetSubMenu Lib "user32" (ByVal h As LongPtr, ByVal n As Long) As LongPtr
Private Declare Function GetMenuItemCount Lib "user32" (ByVal h As LongPtr) As Long
Private Declare Function GetMenuState Lib "user32" (ByVal h As LongPtr, ByVal n As Long, ByVal f As Long) As Long
Private Declare Function GetMenuStringA Lib "user32" (ByVal h As LongPtr, ByVal n As Long, ByVal s As String, ByVal m As Long, ByVal f As Long) As Long
Private Declare Function GetWindowTextA Lib "user32" (ByVal hwnd As LongPtr, ByVal s As String, ByVal n As Long) As Long
Private Declare Function GetClassNameA Lib "user32" (ByVal hwnd As LongPtr, ByVal s As String, ByVal n As Long) As Long
Private Declare Function GetWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal cmd As Long) As LongPtr
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, r As Any) As Long
#Else
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hwnd As Long, lpPoint As Any) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal flags As Long, ByVal dx As Long, ByVal dy As Long, ByVal data As Long, ByVal extra As Long)
Private Declare Sub keybd_event Lib "user32" (ByVal vk As Byte, ByVal scan As Byte, ByVal flags As Long, ByVal extra As Long)
Private Declare Function GetMenu Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetWindowLongA Lib "user32" (ByVal hwnd As Long, ByVal n As Long) As Long
Private Declare Function GetSubMenu Lib "user32" (ByVal h As Long, ByVal n As Long) As Long
Private Declare Function GetMenuItemCount Lib "user32" (ByVal h As Long) As Long
Private Declare Function GetMenuState Lib "user32" (ByVal h As Long, ByVal n As Long, ByVal f As Long) As Long
Private Declare Function GetMenuStringA Lib "user32" (ByVal h As Long, ByVal n As Long, ByVal s As String, ByVal m As Long, ByVal f As Long) As Long
Private Declare Function GetWindowTextA Lib "user32" (ByVal hwnd As Long, ByVal s As String, ByVal n As Long) As Long
Private Declare Function GetClassNameA Lib "user32" (ByVal hwnd As Long, ByVal s As String, ByVal n As Long) As Long
Private Declare Function GetWindow Lib "user32" (ByVal hwnd As Long, ByVal cmd As Long) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, r As Any) As Long
#End If
Public StopIt As String
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function MapVirtualKey Lib "user32" Alias "MapVirtualKeyA" (ByVal c As Long, ByVal t As Long) As Long
Public Where As Object
Private Told As String, Shots As Long, Steps As String, Waits As Long

Public Sub Ev(ByVal E As String)
    Told = Told & " " & E
End Sub

Public Function Taken() As String
    Taken = Told
    Told = ""
End Function

Public Sub Got(ByVal What As String)
    Note What & " |" & Told
    Told = ""
End Sub

Public Sub Pump(ByVal ms As Long)
    Dim t As Single
    t = Timer
    Do
        DoEvents
        Sleep 5
    Loop While (Timer - t) * 1000 < ms
End Sub

#If Win64 Then
Public Function Style(ByVal h As LongPtr) As String
#Else
Public Function Style(ByVal h As Long) As String
#End If
    Style = Hex$(GetWindowLongA(h, -16)) & " " & Hex$(GetWindowLongA(h, -20))
End Function

' The window's menu as Windows has it.
Public Sub Tree(ByVal What As String)
    Note What & " " & Items(GetMenu(Where.hWnd))
End Sub

#If Win64 Then
Private Function Items(ByVal h As LongPtr) As String
#Else
Private Function Items(ByVal h As Long) As String
#End If
    Dim i As Long, s As String, n As Long, f As Long
    If h = 0 Then Items = "none": Exit Function
    For i = 0 To GetMenuItemCount(h) - 1
        s = String$(100, " ")
        n = GetMenuStringA(h, i, s, 100, 1024)
        f = GetMenuState(h, i, 1024)
        Items = Items & " [" & Replace(Left$(s, n), vbTab, "\t") & "]" & Hex$(f And 255)
        If (f And 16) <> 0 Then Items = Items & "{" & Items(GetSubMenu(h, i)) & " }"
    Next
End Function

Private Sub Picture()
    Dim p(0 To 1) As Long
    #If Win64 Then
    Dim d As LongPtr
    #Else
    Dim d As Long
    #End If
    ClientToScreen Where.hWnd, p(0)
    d = GetDC(0)
    BitBlt FKeep.P1.hDC, 0, 0, 780, 540, d, p(0) - 20, p(1) - 60, vbSrcCopy
    ReleaseDC 0, d
    Shots = Shots + 1
    SavePicture FKeep.P1.Image, App.Path & "\shot" & Format$(Shots, "00") & ".bmp"
    Ev "<shot " & Shots & ">"
End Sub

Public Sub Shot(ByVal What As String)
    Pump 150
    Picture
    Got What
End Sub

' The child windows of the MDI form, from the top one on, and what is in the client window.
#If Win64 Then
Public Function Kids(ByVal h As LongPtr) As String
#Else
Public Function Kids(ByVal h As Long) As String
#End If
    Dim s As String, r(0 To 3) As Long, p(0 To 1) As Long, n As Long, cls As String
    ClientToScreen h, p(0)
    h = GetWindow(h, 5)
    Do While h <> 0
        s = String$(100, " "): n = GetClassNameA(h, s, 100): cls = Left$(s, n)
        If InStr(cls, "MDIClient") > 0 Then cls = "MDIClient"
        s = String$(100, " "): n = GetWindowTextA(h, s, 100): s = Left$(s, n)
        GetWindowRect h, r(0)
        If cls = "MDIClient" Then
            Kids = Kids & " client " & (r(0) - p(0)) & "," & (r(1) - p(1)) & " " & (r(2) - r(0)) & "x" & (r(3) - r(1)) & " " & Style(h) & " {" & Kids(h) & " }"
        ElseIf s <> "" Then
            Kids = Kids & " [" & s & "] " & (r(0) - p(0)) & "," & (r(1) - p(1)) & " " & (r(2) - r(0)) & "x" & (r(3) - r(1)) & " " & Style(h)
        End If
        h = GetWindow(h, 2)
    Loop
End Function

#If Win64 Then
Public Function TextOf(ByVal h As LongPtr) As String
#Else
Public Function TextOf(ByVal h As Long) As String
#End If
    Dim s As String, n As Long
    s = String$(100, " "): n = GetWindowTextA(h, s, 100): TextOf = Left$(s, n)
End Function

' Steps for the timer, one every 60 ms: "100 20" the mouse to that place, d u left button down and up, r t the right one, w9 wait 9 more,
' k13 a key, h18 l18 a key down and up, s a picture.
Public Sub Prepare(ByVal What As String)
    Steps = What: Waits = 0
    FKeep.Tick.Enabled = True
End Sub

Public Sub Finish(ByVal Name As String)
    Do While Steps <> ""
        DoEvents
        Sleep 5
    Loop
    Pump 150
    Got Name
    Pump 300
End Sub

Public Sub Play(ByVal What As String, ByVal Name As String)
    Prepare What
    Finish Name
End Sub

Private Function Ext(ByVal vk As Long) As Long
    If vk >= 33 And vk <= 46 Then Ext = 1
End Function

Public Sub NextStep()
    Dim s As String, p As Long, q(0 To 1) As Long, v As Long
    If Waits > 0 Then Waits = Waits - 1: Exit Sub
    p = InStr(Steps & ",", ",")
    s = Trim$(Left$(Steps, p - 1))
    Steps = Mid$(Steps, p + 1)
    If Steps = "" Then FKeep.Tick.Enabled = False
    v = Val(Mid$(s, 2))
    Select Case Left$(s, 1)
    Case "d": mouse_event 2, 0, 0, 0, 0
    Case "u": mouse_event 4, 0, 0, 0, 0
    Case "r": mouse_event 8, 0, 0, 0, 0
    Case "t": mouse_event 16, 0, 0, 0, 0
    Case "w": Waits = v
    Case "s": Picture
    Case "k"
        Ev "[" & v & "]"
        keybd_event v, MapVirtualKey(v, 0), Ext(v), 0
        keybd_event v, MapVirtualKey(v, 0), Ext(v) + 2, 0
    Case "h": keybd_event v, MapVirtualKey(v, 0), Ext(v), 0
    Case "l": keybd_event v, MapVirtualKey(v, 0), Ext(v) + 2, 0
    Case Else
        q(0) = Val(Left$(s, InStr(s, " ") - 1)): q(1) = Val(Mid$(s, InStr(s, " ")))
        ClientToScreen Where.hWnd, q(0)
        SetCursorPos q(0), q(1)
        Ev "[" & s & "]"
    End Select
End Sub
