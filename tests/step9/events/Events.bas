Attribute VB_Name = "Events1"
' Every event that VB6 does not have, on a form and its controls (vb6-lang/26-system-events.md "Forms and controls"). It moves the mouse and
' presses keys: only in a virtual machine. README.md tells how to run it.
Option Explicit

Public Lock1 As New Mutex
Public Told As String             ' what happened in this step
Private mLast As String
Public IsOver As Boolean
Public Limit As Boolean           ' the form may not be wider than 9000 twips
Public Refuse As Boolean          ' Cancel = True everywhere
Public StopKeys As Boolean        ' WindowMessage keeps the letter Q from the text box
Public X0 As Long, Y0 As Long     ' the form's client area on the screen
Public L0 As Long, T0 As Long, R0 As Long, B0 As Long      ' the form on the screen

#If Linux Then
Private Const Edge As Long = 2    ' where the mouse takes hold of the window's edge: outside it
#Else
Private Const Edge As Long = -3
#End If

Sub Main()
    Dim t As Thread
    Console.Show
    FEvents.Show
    Pump 700
    WhereIs
    Set t = CallNew Drive
    Do Until IsOver
        DoEvents
        Pause 5
    Loop
    t.Wait
    Unload FEvents
End Sub

' (On the form's thread.)
Public Sub WhereIs()
    Dim b As Long
    With FEvents
        L0 = .Left \ 15: T0 = .Top \ 15: R0 = L0 + .Width \ 15: B0 = T0 + .Height \ 15
        b = (.Width - .ScaleWidth) \ 30
        X0 = L0 + b: Y0 = B0 - b - .ScaleHeight \ 15
    End With
End Sub

Public Sub Pump(ByVal ms As Long)
    Dim t As Double
    t = Timer
    Do
        DoEvents
        Pause 5
    Loop While (Timer - t) * 1000 < ms
End Sub

' An event: the same again is not told.
Public Sub Ev(ByVal What As String)
    SyncLock Lock1
        If What <> mLast Then Told = Told & " " & What
        mLast = What
    End SyncLock
End Sub

Private Sub Tell(ByVal What As String)
    Pause 300
    SyncLock Lock1
        Console.WriteLine What & ":" & Told
        Told = "": mLast = ""
    End SyncLock
End Sub

Private Sub Drop()
    Pause 300
    SyncLock Lock1
        Told = "": mLast = ""
    End SyncLock
End Sub

Private Sub Rest(ByVal X As Long, ByVal Y As Long)
    MouseTo X0 + X - 9, Y0 + Y
    MouseTo X0 + X, Y0 + Y
    Pause 700
End Sub

Private Sub Drive()
    Dim i As Long
    MouseTo X0 + 300, Y0 + 280
    Drop
    Rest 300, 270: Tell "hover: form"
    Pause 900: Tell "hover: still there"
    Rest 40, 20: Tell "hover: label"
    Rest 40, 60: Tell "hover: picture"
    Rest 120, 90: Tell "hover: label on the picture"
    Rest 300, 40: Tell "hover: text"
    Rest 60, 180: Tell "hover: button"
    ClickAt 8, X0 + 40, Y0 + 60: Tell "side 1: picture"
    ClickAt 16, X0 + 120, Y0 + 90: Tell "side 2: label on the picture"
    ClickAt 8, X0 + 300, Y0 + 40: Tell "side 1: text"
    ClickAt 16, X0 + 300, Y0 + 270: Tell "side 2: form"
    ClickAt 2, X0 + 300, Y0 + 270: Tell "menu: form"
    ClickAt 2, X0 + 40, Y0 + 20: Tell "menu: label"
    ClickAt 2, X0 + 120, Y0 + 90: Tell "menu: label on the picture"
    ClickAt 2, X0 + 60, Y0 + 180: Tell "menu: button"
    ClickAt 1, X0 + 300, Y0 + 40: Drop
    Refuse = True
    ' (the mouse has rested 400 ms after the last click: MouseHover belongs to this step, not to the menu key's)
    ClickAt 2, X0 + 300, Y0 + 40: Pause 400: Tell "menu: text, cancelled"
    KeyPress 93: Tell "menu key: text, cancelled"
    KeyPress 121, 16: Tell "Shift+F10: text, cancelled"
    KeyPress 112: Tell "F1: text, cancelled"
    Refuse = False
    KeyPress 112: Tell "F1: text"
    Refuse = True
    KeyPress 88, 17: Tell "Ctrl+X, nothing selected"
    KeyPress 40, 16: KeyPress 67, 17: Tell "Ctrl+C, cancelled"
    KeyPress 88, 17: Tell "Ctrl+X, cancelled"
    Refuse = False
    KeyPress 67, 17: Tell "Ctrl+C"
    KeyPress 88, 17: Tell "Ctrl+X"
    KeyPress 86, 17: Tell "Ctrl+V"
    KeyPress 90, 17: Tell "Ctrl+Z"
    KeyPress 90, 17: Tell "Ctrl+Z again"
    KeyPress 34: Tell "page down"
    KeyPress 40: Tell "line down"
    StopKeys = True
    KeyPress 81: KeyPress 82: Tell "Q kept away, R not"
    StopKeys = False
    ClickAt 1, X0 + 240, Y0 + 170: Drop
    KeyPress 65, 17: KeyPress 67, 17: Tell "Ctrl+C in the combo box"
    MouseTo X0 + 40, Y0 + 120
    Press 1, True: Pause 1300: Press 1, False: Tell "a dialog while the button is down on the picture"
    MouseTo X0 + 300, Y0 + 280
    Press 4, True: Pause 1300: Press 4, False: Tell "a dialog while the middle button is down on the form"
    ClickAt 1, X0 + 14, Y0 - 10: Tell "menu bar"
    KeyPress 40: Tell "down"
    KeyPress 40: Tell "down again"
    KeyPress 39: Tell "right"
    KeyPress 27: Tell "Esc"
    KeyPress 27: KeyPress 27: KeyPress 27: Tell "all closed"
    MouseTo L0 + 200, T0 + 14
    Press 1, True
    For i = 1 To 8: MouseTo L0 + 200 + i * 5, T0 + 14 + i * 3: Next
    Press 1, False: Tell "moved by its title"
    FEvents.Tag = "tell": Pause 300
    MouseTo R0 + Edge, (T0 + B0) \ 2
    Press 1, True
    For i = 1 To 8: MouseTo R0 + Edge + i * 5, (T0 + B0) \ 2: Next
    Press 1, False: Tell "wider by its right edge"
    FEvents.Tag = "tell": Pause 300
    Limit = True
    MouseTo L0 - Edge, (T0 + B0) \ 2
    Press 1, True
    For i = 1 To 20: MouseTo L0 - Edge - i * 10, (T0 + B0) \ 2: Next
    Press 1, False: Pause 300: Tell "wider by its left edge, up to 9000"
    FEvents.Tag = "size": Tell "then"
    FEvents.Tag = "code": Tell "moved by the program"
    IsOver = True
End Sub
