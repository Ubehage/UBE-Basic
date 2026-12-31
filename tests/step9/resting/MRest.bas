Attribute VB_Name = "MRest"
' The mouse rests while what is below it changes (README.md). VB6 compiles the same source.
Option Explicit

#If Linux Then
Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XSync Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Discard As Long) As Long
Private Declare Function XTestFakeMotionEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Screen_ As Long, ByVal X As Long, ByVal Y As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XTestFakeButtonEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Button As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private Declare Function XKeysymToKeycode Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Sym As LongPtr) As Byte
Private Declare Function XTestFakeKeyEvent Lib "libXtst.so.6" (ByVal Dpy As LongPtr, ByVal Code As Long, ByVal IsDown As Long, ByVal Delay As LongPtr) As Long
Private mDpy As LongPtr
#ElseIf Win64 Then
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Flags As Long) As Long
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As LongPtr)
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As LongPtr)
#Else
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal After As Long, ByVal X As Long, ByVal Y As Long, ByVal Wide As Long, ByVal High As Long, ByVal Flags As Long) As Long
Private Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal Flags As Long, ByVal X As Long, ByVal Y As Long, ByVal Data As Long, ByVal Extra As Long)
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As Long)
#End If

Private mSeen As String, mStep As String

Public Sub Note(ByVal What As String, ByVal Button As Integer, ByVal X As Single, ByVal Y As Single)
    mSeen = mSeen & " " & What & "(" & Button & " " & X & "," & Y & ")"
End Sub

Public Sub Note1(ByVal What As String)
    mSeen = mSeen & " " & What
End Sub

Private Sub Settle(ByVal Seconds As Single)
    Dim t As Double
    t = Timer
    Do While Timer < t + Seconds: DoEvents: Loop
End Sub

' Begins a step: the mouse goes to X, Y of FRest first, when X is not below 0.
Private Sub Begins(ByVal What As String, Optional ByVal X As Long = -1, Optional ByVal Y As Long)
    If X >= 0 Then MouseTo FRest.Left / Screen.TwipsPerPixelX + X, FRest.Top / Screen.TwipsPerPixelY + Y
    Settle 0.25
    mSeen = "": mStep = What
End Sub

' Once: Windows itself sends a move or two here, not always the same number; a repeated one is written once.
Private Sub Ends(Optional ByVal Once As Boolean)
    Dim w() As String, i As Long
    Settle 0.25
    If Once Then
        w = Split(mSeen, " Form.move")
        mSeen = w(0)
        For i = 1 To UBound(w)
            If w(i) <> w(i - 1) Or i = 1 Then mSeen = mSeen & " Form.move" & w(i)
        Next
    End If
    Print #1, mStep & " |" & mSeen
End Sub

Private Sub MouseTo(ByVal X As Long, ByVal Y As Long)
#If Linux Then
    If mDpy = 0 Then mDpy = XOpenDisplay(0)
    XTestFakeMotionEvent mDpy, -1, X, Y, 0
    XSync mDpy, 0
#Else
    SetCursorPos X, Y
#End If
End Sub

Private Sub Button(ByVal IsDown As Boolean)
#If Linux Then
    XTestFakeButtonEvent mDpy, 1, IIf(IsDown, 1, 0), 0
    XSync mDpy, 0
#Else
    mouse_event IIf(IsDown, 2, 4), 0, 0, 0, 0
#End If
End Sub

' A key: a Alt down, A Alt up, f the letter F, v Down, r Enter, 4 F4.
Public Sub Press(ByVal Key As String)
    Dim k As Long
    k = InStr("aAfvr4", Key)
#If Linux Then
    XTestFakeKeyEvent mDpy, XKeysymToKeycode(mDpy, Choose(k, 65513, 65513, 102, 65364, 65293, 65473)), IIf(k = 2, 0, 1), 0
    If k > 2 Then XTestFakeKeyEvent mDpy, XKeysymToKeycode(mDpy, Choose(k, 65513, 65513, 102, 65364, 65293, 65473)), 0, 0
    XSync mDpy, 0
#Else
    keybd_event Choose(k, 18, 18, 70, 40, 13, 115), 0, IIf(k = 2, 2, 0), 0
    If k > 2 Then keybd_event Choose(k, 18, 18, 70, 40, 13, 115), 0, 2, 0
#End If
End Sub

' A step with keys, while the mouse rests at X, Y of the place where FMenu's inside begins; first PopupMenu, if IsPopup.
Private Sub Keyed(ByVal What As String, ByVal Keys As String, ByVal X As Long, ByVal Y As Long, Optional ByVal IsPopup As Boolean)
    MouseTo FMenu.Left / Screen.TwipsPerPixelX + X, FMenu.Top / Screen.TwipsPerPixelY + (FMenu.Height / Screen.TwipsPerPixelY - FMenu.ScaleHeight) + Y
    Settle 0.25
    mSeen = "": mStep = What
    FMenu.Keys = Keys: FMenu.Timer1.Enabled = True
    If IsPopup Then FMenu.PopupMenu FMenu.mnuFile, 0, 20, 20
    Do While FMenu.Timer1.Enabled: DoEvents: Loop
    Ends
End Sub

Sub Main()
    Dim i As Long
    Open App.Path & "/resting.txt" For Output As #1
    FRest.Move 3000, 3000, 6000, 4500
    FRest.Text1.Move 60, 60, 100, 80
    FRest.Picture1.Move 50, 50, 120, 100
    FRest.Command1.Move 250, 20, 100, 30
    FRest.Many(0).Move 250, 60, 60, 20
    FRest.Label1.Move 70, 70, 80, 60
    FRest.Show
#If Linux Then
#Else
    SetWindowPos FRest.hWnd, -1, 0, 0, 0, 0, 3
    SetWindowPos FOver.hWnd, -1, 0, 0, 0, 0, 3
#End If
    Begins "the mouse comes", 200, 200
    MouseTo FRest.Left / Screen.TwipsPerPixelX + 100, FRest.Top / Screen.TwipsPerPixelY + 100
    Ends
    Begins "nothing": Ends
    Begins "a text box comes up below it": FRest.Text1.Visible = True: Ends
    Begins "it moves, the mouse stays in it": FRest.Text1.Move 55, 58: Ends
    Begins "it gets larger": FRest.Text1.Width = 110: Ends
    Begins "its text": FRest.Text1.Text = "other": Ends
    Begins "its color": FRest.Text1.BackColor = vbYellow: Ends
    Begins "its font": FRest.Text1.FontSize = 12: Ends
    Begins "it is disabled": FRest.Text1.Enabled = False: Ends
    Begins "it is enabled": FRest.Text1.Enabled = True: Ends
    Begins "it goes away under the mouse": FRest.Text1.Left = 300: Ends
    Begins "it comes back": FRest.Text1.Left = 60: Ends
    Begins "it is hidden": FRest.Text1.Visible = False: Ends
    Begins "a button elsewhere moves": FRest.Command1.Left = 260: Ends
    Begins "a button elsewhere is hidden": FRest.Command1.Visible = False: Ends
    Begins "a button elsewhere is shown": FRest.Command1.Visible = True: Ends
    Begins "a hidden text box moves": FRest.Text1.Top = 62: Ends
    Begins "the caption of a button elsewhere": FRest.Command1.Caption = "Caption": Ends
    Begins "a label comes up below it": FRest.Label1.Visible = True: Ends
    Begins "the label goes": FRest.Label1.Visible = False: Ends
    Begins "a picture box and in front of it a text box": FRest.Picture1.Visible = True: FRest.Text1.Visible = True: FRest.Text1.ZOrder: Ends
    Begins "the picture box to the front": FRest.Picture1.ZOrder: Ends
    Begins "the text box to the front": FRest.Text1.ZOrder: Ends
    Begins "both hidden": FRest.Picture1.Visible = False: FRest.Text1.Visible = False: Ends
    Begins "shown and hidden at once": FRest.Text1.Visible = True: FRest.Text1.Visible = False: Ends
    Begins "a button is loaded elsewhere": Load FRest.Many(1): FRest.Many(1).Top = 100: FRest.Many(1).Visible = True: Ends
    Begins "20 changes": For i = 1 To 20: FRest.Many(1).Left = 200 + i: Next: Ends True
    Begins "20 changes with DoEvents": For i = 1 To 20: FRest.Many(1).Left = 230 - i: DoEvents: Next: Ends True
    Begins "it comes below the mouse": FRest.Many(1).Move 80, 90: Ends
    Begins "it is unloaded": Unload FRest.Many(1): Ends
    Begins "the form moves": FRest.Move FRest.Left + 300, FRest.Top + 150: Ends
    Begins "the form gets larger": FRest.Height = FRest.Height + 150: Ends
    Begins "the form is painted": FRest.Refresh: Ends
    Begins "another form over it": FOver.Move FRest.Left, FRest.Top: FOver.Show: Ends
    Begins "that is hidden": FOver.Hide: Ends
    Begins "the form is hidden": FRest.Hide: Ends
    Begins "the form is shown": FRest.Show: Ends True
    Begins "a button goes down", 300, 30: Button True: Ends
    Begins "a text box comes up below it": FRest.Text1.Move 250, 10: FRest.Text1.Visible = True: FRest.Text1.ZOrder: Ends
    Begins "the button is hidden, still held": FRest.Command1.Visible = False: Ends
    Begins "the button goes up": Button False: Ends
    Begins "the text box is hidden": FRest.Text1.Visible = False: Ends
    FRest.Command1.Visible = True
    Begins "a button comes below the mouse": FRest.Command1.Move 250, 20: Ends
    Begins "a button goes down again": Button True: Ends
    Begins "and up": Button False: Ends
    Begins "the button is disabled": FRest.Command1.Enabled = False: Ends
    Begins "the button is enabled": FRest.Command1.Enabled = True: Ends
    Begins "the mouse goes to the form", 30, 200: Ends
    Begins "it goes down on the form": Button True: Ends
    Begins "a picture box comes up below it": FRest.Picture1.Move 10, 150: FRest.Picture1.Visible = True: Ends
    Begins "it goes up on the form": Button False: Ends
    Begins "it goes down on the picture box": Button True: Ends
    Begins "it goes up on the picture box": Button False: Ends
    Begins "the picture box is disabled": FRest.Picture1.Enabled = False: Ends
    Begins "the picture box is enabled": FRest.Picture1.Enabled = True: Ends
    Begins "the picture box is painted": FRest.Picture1.Refresh: Ends
    Begins "the picture box is hidden": FRest.Picture1.Visible = False: Ends
    FRest.Hide
    FMenu.Move 3000, 3000
    FMenu.Show
#If Linux Then
#Else
    SetWindowPos FMenu.hWnd, -1, 0, 0, 0, 0, 3
#End If
    Keyed "(the menus' form gets the focus)", "", 200, 200
    Button True: Button False: Settle 0.5
    Keyed "a menu opens by keys, the mouse is not on it", "afAvr", 200, 200
    Keyed "a menu opens by keys below the mouse", "afAvr", 40, 90
    Keyed "a menu of PopupMenu, the mouse is not on it", "vr", 300, 200, True
    Keyed "a menu of PopupMenu below the mouse", "vr", 60, 90, True
    FMenu.Combo1.SetFocus
    Keyed "a list opens by F4, the mouse is not on it", "4vr", 30, 200
    Keyed "a list opens by F4 below the mouse", "4vr", 240, 74
    Unload FMenu
    Close #1
    Unload FOver
    Unload FRest
    End
End Sub
