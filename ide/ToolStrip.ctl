VERSION 5.00
Begin VB.UserControl ToolStrip
   AutoRedraw      =   -1  'True
   ClientHeight    =   450
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   MousePointer    =   1  'Arrow
   ScaleHeight     =   30
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   320
End
Attribute VB_Name = "ToolStrip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A row of buttons with icons, and a text at its end.
Option Explicit

Public Event Clicked(ByVal Key As String)

Private mKey(0 To 63) As String, mPicture(0 To 63) As String, mHint(0 To 63) As String, mOn(0 To 63) As Boolean, mDown(0 To 63) As Boolean
Private mAt(0 To 63) As Long
Private mCount As Long
Private mHot As Long, mPressed As Long
Private mNote As String

Private Sub UserControl_Initialize()
    mHot = -1: mPressed = -1
    UserControl.Font.Name = UiFace: UserControl.Font.Size = UiPoints
End Sub

' Key "" is a gap.
Public Sub AddButton(ByVal Key As String, Optional ByVal IconName As String, Optional ByVal Hint As String)
    mKey(mCount) = Key: mPicture(mCount) = IconName: mHint(mCount) = Hint: mOn(mCount) = True
    mCount = mCount + 1
End Sub

Public Sub SetButton(ByVal Key As String, ByVal IsOn As Boolean, Optional ByVal IsDown As Boolean)
    Dim k As Long
    For k = 0 To mCount - 1
        If mKey(k) = Key Then
            If mOn(k) <> IsOn Or mDown(k) <> IsDown Then mOn(k) = IsOn: mDown(k) = IsDown: Draw
            Exit Sub
        End If
    Next
End Sub

' Another tip for the button.
Public Sub SetHint(ByVal Key As String, ByVal Hint As String)
    Dim k As Long
    For k = 0 To mCount - 1
        If mKey(k) = Key Then
            If mHint(k) <> Hint Then mHint(k) = Hint: If k = mHot Then Extender.ToolTipText = Hint
            Exit Sub
        End If
    Next
End Sub

Public Property Let Note(ByVal Text As String)
    If mNote <> Text Then mNote = Text: Draw
End Property

Public Sub Draw()
    Dim k As Long, x As Long, s As Long, y As Long
    Fill 0, 0, ScaleWidth, ScaleHeight, cFace
    Fill 0, ScaleHeight - 1, ScaleWidth, ScaleHeight, cEdge
    s = Dp(24): y = (ScaleHeight - s) \ 2: x = Dp(4)
    For k = 0 To mCount - 1
        mAt(k) = x
        If mKey(k) = "" Then
            Fill x + Dp(3), y + Dp(3), x + Dp(4), y + s - Dp(3), cEdge
            x = x + Dp(8)
        Else
            If mOn(k) And (k = mHot Or mDown(k)) Then Fill x, y, x + s, y + s, IIf(k = mPressed Or mDown(k), cChosen, cHover)
            DrawIcon mPicture(k), x + Dp(3), y + Dp(3), IIf(mOn(k), -1, cThumb)
            x = x + s + Dp(1)
        End If
    Next
    If mNote <> "" And ScaleWidth - TextWidth(mNote) - Dp(10) > x Then Write1 ScaleWidth - TextWidth(mNote) - Dp(10), (ScaleHeight - TextHeight("A")) \ 2, mNote, cSoft
End Sub

Private Function ButtonAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim k As Long
    ButtonAt = -1
    If Y < 0 Or Y >= ScaleHeight Then Exit Function
    For k = 0 To mCount - 1
        If mKey(k) <> "" And X >= mAt(k) And X < mAt(k) + Dp(24) Then ButtonAt = k: Exit Function
    Next
End Function

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = ButtonAt(X, Y)
    If k = mHot Then Exit Sub
    mHot = k
    If k >= 0 Then Extender.ToolTipText = mHint(k) Else Extender.ToolTipText = ""
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseMove"
End Sub

Private Sub UserControl_MouseLeave()
    On Error GoTo Fault
    mHot = -1
    Extender.ToolTipText = ""
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseLeave"
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If Button <> 1 Then Exit Sub
    mPressed = ButtonAt(X, Y)
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseDown"
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = mPressed
    mPressed = -1
    Draw
    If k >= 0 Then If k = ButtonAt(X, Y) And mOn(k) Then RaiseEvent Clicked(mKey(k))
    Exit Sub
Fault:
    Oops "UserControl_MouseUp"
End Sub

Private Sub UserControl_DblClick()
    On Error GoTo Fault
    If mHot >= 0 Then mPressed = mHot
    Exit Sub
Fault:
    Oops "UserControl_DblClick"
End Sub

Private Sub UserControl_Resize()
    On Error GoTo Fault
    Draw
    Exit Sub
Fault:
    Oops "UserControl_Resize"
End Sub

' ---------------------------------------------------------------- strokes (the same in every control that draws itself)

Private Sub Fill(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
    If X2 > X1 And Y2 > Y1 Then Line (X1, Y1)-(X2 - 1, Y2 - 1), Color, BF
End Sub

Private Sub Write1(ByVal X As Long, ByVal Y As Long, ByVal Text As String, ByVal Color As Long)
    CurrentX = X: CurrentY = Y
    ForeColor = Color
    Print Text;
End Sub

Private Function Fitting(ByVal Text As String, ByVal Wide As Long) As String
    Dim n As Long
    Fitting = Text
    If TextWidth(Text) <= Wide Then Exit Function
    For n = Len(Text) - 1 To 1 Step -1
        If TextWidth(Left$(Text, n) & "...") <= Wide Then Fitting = Left$(Text, n) & "...": Exit Function
    Next
    Fitting = ""
End Function

' An icon of Theme.IconOf, all in one colour when Tint is not -1.
Private Sub DrawIcon(ByVal Name As String, ByVal X As Long, ByVal Y As Long, ByVal Tint As Long)
    Dim w() As String, v() As String, k As Long, i As Long, n(0 To 3) As Long, c As Long, d As Long
    w = Split(IconOf(Name), " ")
    c = IIf(Tint = -1, cInk, Tint)
    For k = 0 To UBound(w)
        v = Split(Mid$(w(k), 2) & ",0,0,0", ",")
        For i = 0 To 3: n(i) = Dp(Val(v(i))): Next
        Select Case Left$(w(k), 1)
        Case "#": If Tint = -1 Then c = IconTint(Val(v(0)))
        Case "l": Line (X + n(0), Y + n(1))-(X + n(2), Y + n(3)), c: PSet (X + n(2), Y + n(3)), c
        Case "b": Line (X + n(0), Y + n(1))-(X + n(2), Y + n(3)), c, B
        Case "f": Fill X + n(0), Y + n(1), X + n(2) + 1, Y + n(3) + 1, c
        Case "c": FillStyle = 1: Circle (X + n(0), Y + n(1)), n(2), c
        Case "d": FillStyle = 0: FillColor = c: Circle (X + n(0), Y + n(1)), n(2), c: FillStyle = 1
        Case "t"
            d = (n(2) - n(1)) \ 2
            For i = 0 To d
                Fill X + n(0) + i, Y + n(1) + i, X + n(0) + i + 1, Y + n(2) - i + 1, c
                If i < d Then Fill X + n(0) + i + 1, Y + n(1) + i + 1, X + n(0) + i + 2, Y + n(2) - i, c
            Next
        End Select
    Next
End Sub
