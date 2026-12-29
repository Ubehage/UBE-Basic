Attribute VB_Name = "TouchIn"
' Two fingers that a program moves: on Windows by its own touch injection, on Linux by linux/touch.py, which plays a touch screen (it reads a pipe).
Option Explicit
#If Not Linux Then
Private Declare Function InitializeTouchInjection Lib "user32" (ByVal maxCount As Long, ByVal dwMode As Long) As Long
Private Declare Function InjectTouchInput Lib "user32" (ByVal count As Long, ByVal contacts As LongPtr) As Long
Private Declare Function CreateSyntheticPointerDevice Lib "user32" (ByVal pointerType As Long, ByVal maxCount As Long, ByVal mode As Long) As LongPtr
Private Declare Function InjectSyntheticPointerInput Lib "user32" (ByVal device As LongPtr, ByVal pointerInfo As LongPtr, ByVal count As Long) As Long
Private Type PenInfo                       ' POINTER_TYPE_INFO with a POINTER_PEN_INFO
    Type1 As Long
    Pad0 As Long
    Kind As Long
    Id As Long
    Frame As Long
    Flags As Long
    Device As LongPtr
    Target As LongPtr
    X As Long
    Y As Long
    Rest(0 To 5) As LongPtr
    ButtonChange As Long
    Pad As Long
    PenFlags As Long
    Mask As Long
    Pressure As Long
    Rotation As Long
    Tilt(0 To 1) As Long
    More(0 To 7) As Long
End Type
Private PenDevice As LongPtr
Private Type Contact                       ' POINTER_TOUCH_INFO
    Kind As Long
    Id As Long
    Frame As Long
    Flags As Long
    Device As LongPtr
    Target As LongPtr
    X As Long
    Y As Long
    Rest(0 To 5) As LongPtr
    ButtonChange As Long
    Pad As Long
    TouchFlags As Long
    Mask As Long
    Area(0 To 7) As Long
    Orientation As Long
    Pressure As Long
End Type
Private Down(0 To 1) As Boolean
Private C(0 To 1) As Contact
Private IsReady As Boolean
#End If

' What: 0 down, 1 moves, 2 up. X1 and Y1 are for finger 0, X2 and Y2 for finger 1; Which: 1, 2 or 3 for both.
Public Sub Fingers(ByVal Which As Long, ByVal What As Long, ByVal X1 As Long, ByVal Y1 As Long, Optional ByVal X2 As Long, Optional ByVal Y2 As Long)
    #If Linux Then
    Open "/tmp/touch.pipe" For Append As #9
    Print #9, "T " & Which & " " & What & " " & X1 & " " & Y1 & " " & X2 & " " & Y2
    Close #9
    #Else
    Dim i As Long, n As Long, s(0 To 1) As Contact
    If Not IsReady Then IsReady = True: InitializeTouchInjection 2, 3
    For i = 0 To 1
        If (Which And (i + 1)) <> 0 Then
            C(i).Kind = 2: C(i).Id = i: C(i).Mask = 7: C(i).Orientation = 90: C(i).Pressure = 512
            If What < 2 Then C(i).X = IIf(i = 0, X1, X2): C(i).Y = IIf(i = 0, Y1, Y2)
            C(i).Flags = Choose(What + 1, &H10006, &H20006, &H40000)
            C(i).Area(0) = C(i).X - 2: C(i).Area(1) = C(i).Y - 2: C(i).Area(2) = C(i).X + 2: C(i).Area(3) = C(i).Y + 2
            s(n) = C(i): n = n + 1
            Down(i) = What < 2
        ElseIf Down(i) Then
            C(i).Flags = &H20006
            s(n) = C(i): n = n + 1
        End If
    Next
    If InjectTouchInput(n, VarPtr(s(0))) = 0 Then Console.WriteLine "InjectTouchInput fails " & Err.LastDllError
    #End If
    Pause 40
End Sub

' The pen. What: 0 down, 1 moves, 2 up, 3 comes near, 4 goes away; Force: 0 to 1.
Public Sub PenDoes(ByVal What As Long, ByVal X As Long, ByVal Y As Long, ByVal Force As Double)
    #If Linux Then
    Open "/tmp/touch.pipe" For Append As #9
    Print #9, "P " & What & " " & X & " " & Y & " " & CLng(Force * 1000)
    Close #9
    #Else
    Dim p As PenInfo
    If PenDevice = 0 Then PenDevice = CreateSyntheticPointerDevice(3, 1, 1)
    p.Type1 = 3: p.Kind = 3: p.X = X: p.Y = Y: p.Mask = 1: p.Pressure = Force * 1024
    p.Flags = Choose(What + 1, &H10006, IIf(Force > 0, &H20006, &H20002), &H40002, &H20002, &H20000)
    If InjectSyntheticPointerInput(PenDevice, VarPtr(p), 1) = 0 Then Console.WriteLine "InjectSyntheticPointerInput fails " & Err.LastDllError
    #End If
    Pause 40
End Sub

#If Linux Then
' Two fingers on the touchpad, 0 to 1000 each way. What: 0 down, 1 move, 2 up.
Public Sub PadDoes(ByVal What As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    Open "/tmp/touch.pipe" For Append As #9
    Print #9, "D " & What & " " & X1 & " " & Y1 & " " & X2 & " " & Y2
    Close #9
    Pause 40
End Sub
#End If
