Attribute VB_Name = "Mdi1"
' The same events on an MDI form and its child, and on a control array; What's This help. As Events.bas: only in a virtual machine.
Option Explicit

Public Lock1 As New Mutex
Public Told As String
Private mLast As String
Public IsOver As Boolean
Public Refuse As Boolean
Public Wish As String             ' what the other thread wants done on the forms' thread
Public MX As Long, MY As Long     ' on the screen: the area of the children, the child, its client area, the frame
Public KX As Long, KY As Long, KR As Long, KB As Long
Public CX As Long, CY As Long
Public L0 As Long, T0 As Long

Sub Main()
    Dim t As Thread
    Console.Show
    FFrame.Show
    FKid.Show
    FKid.Move 750, 300, 4800, 3000
    Pump 700
    WhereIs
    Set t = CallNew Drive
    Do Until IsOver
        DoEvents
        If Wish <> "" Then DoWish
        Pause 5
    Loop
    t.Wait
    Unload FFrame
End Sub

Private Sub DoWish()
    Dim w As String
    w = Wish: Wish = ""
    Select Case w
    Case "where": WhereIs: Ev "at " & FKid.Left & "," & FKid.Top & " " & FKid.Width & "x" & FKid.Height
    Case "what": FKid.WhatsThisMode
    End Select
End Sub

Private Sub WhereIs()
    Dim b As Long
    With FFrame
        L0 = .Left \ 15: T0 = .Top \ 15
        b = (.Width - .ScaleWidth) \ 30
        MX = L0 + b: MY = T0 + .Height \ 15 - b - .ScaleHeight \ 15
    End With
    With FKid
        KX = MX + .Left \ 15: KY = MY + .Top \ 15
        KR = KX + .Width \ 15: KB = KY + .Height \ 15
        b = (.Width - .ScaleWidth) \ 30
        CX = KX + b: CY = KB - b - .ScaleHeight \ 15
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

Private Sub Drive()
    Dim i As Long
    MouseTo MX + 500, MY + 300: Pause 300
    Told = ""
    ClickAt 2, MX + 500, MY + 300: Tell "menu: the area of the children"
    ClickAt 2, MX + 500, MY - 25: Tell "menu: picture on the frame"
    ClickAt 2, CX + 200, CY + 100: Tell "menu: child"
    Refuse = True
    ClickAt 2, CX + 20, CY + 45: Tell "menu: text 1, cancelled"
    Refuse = False
    ClickAt 1, CX + 20, CY + 45: Tell "click on text 1"
    KeyPress 112: Tell "F1 there"
    KeyPress 65: Tell "A"
    Wish = "what": Pause 300
    ClickAt 1, CX + 20, CY + 15: Tell "What's This on text 0"
    Wish = "what": Pause 300
    ClickAt 1, CX + 20, CY + 80: Tell "What's This on the label"
    Wish = "what": Pause 300
    ClickAt 1, CX + 200, CY + 100: Tell "What's This on the child"
    Wish = "what": Pause 300
    KeyPress 27: Tell "What's This, Esc"
    ClickAt 1, CX + 200, CY + 100: Tell "click on the child"
    KeyPress 18: Tell "Alt"
    KeyPress 40: Tell "down"
    KeyPress 27: KeyPress 27: Tell "Esc"
    MouseTo KX + 60, KY + 12
    Press 1, True
    For i = 1 To 6: MouseTo KX + 60 - i * 12, KY + 12 + i * 2: Next
    Press 1, False: Tell "child moved to the left, not beyond 0"
    Wish = "where": Tell "then"
    MouseTo KR - 3, (KY + KB) \ 2
    Press 1, True
    For i = 1 To 8: MouseTo KR - 3 + i * 10, (KY + KB) \ 2: Next
    Press 1, False: Tell "child wider, not beyond 5400"
    Wish = "where": Tell "then"
    MouseTo KX + 100, KB - 3
    Press 1, True
    For i = 1 To 4: MouseTo KX + 100, KB - 3 + i * 10: Next
    KeyPress 27
    Press 1, False: Tell "child higher, then Esc"
    Wish = "where": Tell "then"
    MouseTo L0 + 200, T0 + 14
    Press 1, True
    For i = 1 To 4: MouseTo L0 + 200 + i * 5, T0 + 14 + i * 3: Next
    Press 1, False: Tell "frame moved"
    IsOver = True
End Sub
