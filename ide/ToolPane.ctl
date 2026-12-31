VERSION 5.00
Begin VB.UserControl ToolPane 
   AutoRedraw      =   -1  'True
   ClientHeight    =   6000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1050
   MousePointer    =   1  'Arrow
   ScaleHeight     =   400
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   70
End
Attribute VB_Name = "ToolPane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The toolbox: the pointer and a tool for each kind of control that a form can have (ide/DESIGN.md "The windows").
Option Explicit

Public Event ToolPicked(ByVal Class As String, ByVal Keep As Boolean)      ' "": the pointer
Public Event ToolPut(ByVal Class As String)                                ' a double click: one in the middle of the form
Public Event CloseAsked()

Private mClass() As String, mIcons() As String, mCount As Long
Private mColors() As String               ' of a control of the project: its ToolboxBitmap
Private mOnForm As Boolean
Private mChosen As Long, mHot As Long, mLast As Long
Private mTop As Long                      ' rows above the first one that is seen

Private Sub UserControl_Initialize()
    UserControl.Font.Name = UiFace: UserControl.Font.Size = UiPoints
    mHot = -1: mLast = -1
    SetTools "", "", False
End Sub

' Own: "Project1.Meter|..." the project's own controls; Foreign: those of libraries; OnForm: for a form (the OLE control stands on nothing else).
Public Sub SetTools(ByVal Own As String, ByVal Foreign As String, ByVal OnForm As Boolean)
    Dim w() As String, k As Long, was As String
    If mCount > 0 Then was = mClass(mChosen)
    mOnForm = OnForm
    w = Split("|VB." & Replace(ToolClasses(), "|", "|VB.") & IIf(Own = "", "", "|" & Own) & IIf(Foreign = "", "", "|" & Foreign), "|")
    mCount = UBound(w) + 1
    ReDim mClass(0 To mCount): ReDim mIcons(0 To mCount): ReDim mColors(0 To mCount)
    mChosen = 0
    For k = 0 To mCount - 1
        mClass(k) = w(k)
        If k = 0 Then
            mIcons(k) = "tool-pointer"
        ElseIf Left$(w(k), 3) = "VB." Then
            mIcons(k) = "tool-" & LCase$(Mid$(w(k), 4))
        Else
            mIcons(k) = IIf(InStr("|" & Own & "|", "|" & w(k) & "|") > 0, "control", "tool-foreign")
        End If
        If w(k) = was Then mChosen = k
    Next
    Draw
End Sub

' The bitmap of a control of the project, as HostBook.ToolColors gives it.
Public Sub SetColors(ByVal Class As String, ByVal Colors As String)
    Dim k As Long
    For k = 1 To mCount - 1
        If mClass(k) = Class Then mColors(k) = Colors
    Next
    Draw
End Sub

Private Function IsOff(ByVal Index As Long) As Boolean
    IsOff = Not mOnForm And mClass(Index) = "VB.OLE"
End Function

Private Sub DrawColors(ByVal Colors As String, ByVal X As Long, ByVal Y As Long)
    Dim w() As String, k As Long, i As Long, j As Long
    w = Split(Colors, ",")
    For k = 0 To UBound(w)
        If w(k) <> "-1" Then i = k Mod 16: j = k \ 16: Fill X + Dp(i), Y + Dp(j), X + Dp(i + 1), Y + Dp(j + 1), CLng(w(k))
    Next
End Sub

Public Property Get Class() As String
    Class = mClass(mChosen)
End Property

' "": the pointer.
Public Sub Choose1(ByVal Class As String)
    Dim k As Long
    mChosen = 0
    For k = 1 To mCount - 1
        If mClass(k) = Class Then mChosen = k
    Next
    Draw
End Sub

Private Function CellSize() As Long
    CellSize = Dp(30)
End Function

Private Function TitleHigh() As Long
    TitleHigh = Dp(20)
End Function

Private Function Columns() As Long
    Columns = (ScaleWidth - Dp(4)) \ CellSize()
    If Columns < 1 Then Columns = 1
End Function

Public Sub Draw()
    Dim k As Long, x As Long, y As Long, s As Long, n As Long
    s = CellSize(): n = Columns()
    Fill 0, 0, ScaleWidth, ScaleHeight, cPaper
    Do While mTop > 0 And TitleHigh() + ((mCount + n - 1) \ n - mTop) * s + s <= ScaleHeight
        mTop = mTop - 1
    Loop
    For k = 0 To mCount - 1
        x = Dp(3) + (k Mod n) * s: y = TitleHigh() + Dp(3) + (k \ n - mTop) * s
        If k \ n >= mTop Then
            If k = mChosen Then
                Fill x, y, x + s - Dp(1), y + s - Dp(1), cChosen
            ElseIf k = mHot Then
                Fill x, y, x + s - Dp(1), y + s - Dp(1), cHover
            End If
            If mColors(k) <> "" Then DrawColors mColors(k), x + Dp(7), y + Dp(7) Else DrawIcon mIcons(k), x + Dp(6), y + Dp(6), IIf(IsOff(k), cEdge, -1)
        End If
    Next
    Fill 0, 0, ScaleWidth, TitleHigh(), cHeading
    UserControl.Font.Bold = True
    Write1 Dp(5), (TitleHigh() - TextHeight("A")) \ 2, "General", cInk
    UserControl.Font.Bold = False
    ' (the cross)
    x = ScaleWidth - Dp(12): y = TitleHigh() \ 2
    Line (x, y - Dp(4))-(x + Dp(8), y + Dp(4)), cSoft
    Line (x + Dp(7), y - Dp(4))-(x - 1, y + Dp(4)), cSoft
End Sub

Private Function ToolAt(ByVal X As Long, ByVal Y As Long) As Long
    Dim c As Long, r As Long
    ToolAt = -1
    If X < Dp(3) Or Y < TitleHigh() + Dp(3) Or Y >= ScaleHeight Then Exit Function
    c = (X - Dp(3)) \ CellSize(): r = (Y - TitleHigh() - Dp(3)) \ CellSize() + mTop
    If c >= Columns() Then Exit Function
    If r * Columns() + c < mCount Then ToolAt = r * Columns() + c
End Function

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    k = ToolAt(X, Y)
    If k = mHot Then Exit Sub
    mHot = k
    If k < 0 Then
        Extender.ToolTipText = ""
    ElseIf k = 0 Then
        Extender.ToolTipText = "Pointer"
    Else
        Extender.ToolTipText = Mid$(mClass(k), InStrRev(mClass(k), ".") + 1)
    End If
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseMove"
End Sub

Private Sub UserControl_MouseLeave()
    On Error GoTo Fault
    mHot = -1
    Draw
    Exit Sub
Fault:
    Oops "UserControl_MouseLeave"
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Long
    On Error GoTo Fault
    If Button <> 1 Then Exit Sub
    If Y < TitleHigh() Then
        If X >= ScaleWidth - Dp(16) Then RaiseEvent CloseAsked
        Exit Sub
    End If
    k = ToolAt(X, Y)
    If k < 0 Then Exit Sub
    If IsOff(k) Then mLast = -1: Exit Sub
    mChosen = k: mLast = k
    Draw
    RaiseEvent ToolPicked(mClass(k), (Shift And 2) <> 0)
    Exit Sub
Fault:
    Oops "UserControl_MouseDown"
End Sub

Private Sub UserControl_DblClick()
    On Error GoTo Fault
    If mLast > 0 Then RaiseEvent ToolPut(mClass(mLast))
    Exit Sub
Fault:
    Oops "UserControl_DblClick"
End Sub

Private Sub UserControl_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    mTop = mTop - Sgn(Delta)
    If mTop < 0 Then mTop = 0
    If mTop > (mCount - 1) \ Columns() Then mTop = (mCount - 1) \ Columns()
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
