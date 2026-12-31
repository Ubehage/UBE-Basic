VERSION 5.00
Begin VB.UserControl TabRow
   AutoRedraw      =   -1  'True
   ClientHeight    =   420
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   MousePointer    =   1  'Arrow
   ScaleHeight     =   28
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   320
End
Attribute VB_Name = "TabRow"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A row of tabs.
Option Explicit

Public Event Picked(ByVal Index As Long)
Public Event CloseAsked(ByVal Index As Long)
Public Event MenuAsked(ByVal Index As Long)

Private mText() As String, mChanged() As Boolean, mAt() As Long, mWidth() As Long
Private mCount As Long, mChosen As Long, mFirst As Long, mHot As Long, mHotClose As Boolean
Private mActive As Boolean, mCloses As Boolean

Private Sub UserControl_Initialize()
    ReDim mText(0 To 31): ReDim mChanged(0 To 31): ReDim mAt(0 To 32): ReDim mWidth(0 To 32)
    mHot = -1: mChosen = -1: mCloses = True
    UserControl.Font.Name = UiFace: UserControl.Font.Size = UiPoints
End Sub

Public Property Let CanClose(ByVal Yes As Boolean)
    mCloses = Yes
End Property

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Let Count(ByVal N As Long)
    If N > UBound(mText) + 1 Then ReDim Preserve mText(0 To 2 * N): ReDim Preserve mChanged(0 To 2 * N): ReDim mAt(0 To 2 * N): ReDim mWidth(0 To 2 * N)
    mCount = N
End Property

Public Sub SetTab(ByVal Index As Long, ByVal Text As String, ByVal Changed As Boolean)
    mText(Index) = Text: mChanged(Index) = Changed
End Sub

Public Property Get Chosen() As Long
    Chosen = mChosen
End Property

Public Property Let Chosen(ByVal Index As Long)
    mChosen = Index
End Property

Public Property Let Active(ByVal Yes As Boolean)
    If mActive <> Yes Then mActive = Yes: Draw
End Property

Private Sub Places()
    Dim k As Long, x As Long
    For k = mFirst To mCount - 1
        mAt(k) = x
        mWidth(k) = TextWidth(mText(k)) + Dp(20) + IIf(mCloses, Dp(16), 0)
        x = x + mWidth(k) + Dp(1)
    Next
End Sub

Public Sub Draw()
    Dim k As Long, y As Long, x As Long, c As Long
    If mFirst >= mCount Then mFirst = 0
    If mChosen >= 0 And mChosen < mFirst Then mFirst = mChosen
    Places
    If mChosen < mCount And mChosen >= 0 Then
        Do While mFirst < mChosen And mAt(mChosen) + mWidth(mChosen) > ScaleWidth
            mFirst = mFirst + 1
            Places
        Loop
    End If
    Fill 0, 0, ScaleWidth, ScaleHeight, cHeading
    Fill 0, ScaleHeight - 1, ScaleWidth, ScaleHeight, cEdge
    y = (ScaleHeight - TextHeight("A")) \ 2
    For k = mFirst To mCount - 1
        If mAt(k) >= ScaleWidth Then Exit For
        If k = mChosen Then
            Fill mAt(k), Dp(2), mAt(k) + mWidth(k), ScaleHeight, cPaper
            Fill mAt(k), 0, mAt(k) + mWidth(k), Dp(2), IIf(mActive, cNavy, cEdge)
        ElseIf k = mHot Then
            Fill mAt(k), 0, mAt(k) + mWidth(k), ScaleHeight - 1, cHover
        End If
        Fill mAt(k) + mWidth(k), Dp(3), mAt(k) + mWidth(k) + Dp(1), ScaleHeight - Dp(4), cEdge
        Write1 mAt(k) + Dp(10), y, mText(k), IIf(k = mChosen, cInk, cSoft)
        If mCloses Then
            x = mAt(k) + mWidth(k) - Dp(16): c = ScaleHeight \ 2
            If k = mHot And mHotClose Then Fill x - Dp(3), c - Dp(7), x + Dp(12), c + Dp(8), cThumb
            If mChanged(k) And Not (k = mHot And mHotClose) Then
                FillStyle = 0: FillColor = cNavy
                Circle (x + Dp(4), c), Dp(3), cNavy
                FillStyle = 1
            ElseIf k = mHot Or k = mChosen Then
                Line (x, c - Dp(4))-(x + Dp(9), c + Dp(5)), cInk
                Line (x + Dp(8), c - Dp(4))-(x - 1, c + Dp(5)), cInk
            End If
        End If
    Next
End Sub

Private Function TabAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim k As Long
    TabAt = -1
    If Y < 0 Or Y >= ScaleHeight Then Exit Function
    For k = mFirst To mCount - 1
        If X >= mAt(k) And X < mAt(k) + mWidth(k) Then TabAt = k: Exit Function
    Next
End Function

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long, c As Boolean
    On Error GoTo Fault
    k = TabAt(X, Y)
    If k >= 0 And mCloses Then c = X >= mAt(k) + mWidth(k) - Dp(19)
    If k = mHot And c = mHotClose Then Exit Sub
    mHot = k: mHotClose = c
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseMove"
End Sub

Private Sub UserControl_MouseLeave()
    On Error GoTo Fault
    mHot = -1: mHotClose = False
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseLeave"
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = TabAt(X, Y)
    If k < 0 Then Exit Sub
    If Button = 4 Then RaiseEvent CloseAsked(k): Exit Sub
    If Button = 1 And mCloses Then If X >= mAt(k) + mWidth(k) - Dp(19) Then Exit Sub
    RaiseEvent Picked(k)
    If Button = 2 Then RaiseEvent MenuAsked(k)
    Exit Sub
Fault:
    Oops "UserControl_MouseDown"
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = TabAt(X, Y)
    If k >= 0 And Button = 1 And mCloses Then If X >= mAt(k) + mWidth(k) - Dp(19) Then RaiseEvent CloseAsked(k)
    Exit Sub
Fault:
    Oops "UserControl_MouseUp"
End Sub

Private Sub UserControl_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    If Delta > 0 And mFirst > 0 Then mFirst = mFirst - 1
    If Delta < 0 And mFirst < mCount - 1 Then mFirst = mFirst + 1
    Places
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseWheel"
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
