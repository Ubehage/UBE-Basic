VERSION 5.00
Begin VB.UserControl CodeMap
   AutoRedraw      =   -1  'True
   CanGetFocus     =   0   'False
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1650
   MousePointer    =   1  'Arrow
   ScaleHeight     =   240
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   110
End
Attribute VB_Name = "CodeMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The code overview in an editor (ide/DESIGN.md "The code overview"): shows what Overview draws, and tells CodeBox where the mouse wants the text.
Option Explicit

Public Event Scrolled(ByVal Top As Long)
Public Event Rolled(ByVal Delta As Single)
Public Event Pressed()

Private mPlan As Overview
Private mPulls As Boolean

Private Sub UserControl_Initialize()
    Set mPlan = New Overview
End Sub

Public Property Set Buffer(ByVal NewBuffer As TextBuffer)
    Set mPlan.Buffer = NewBuffer
End Property

' The colours of the theme, and the width of a tab.
Public Sub Looks(ByVal TabSize As Long)
    mPlan.TabSize = TabSize
    mPlan.SetColor mcPaper, cPaper: mPlan.SetColor mcInk, cInk: mPlan.SetColor mcWord, cWord: mPlan.SetColor mcComment, cComment
    mPlan.SetColor mcEdge, cEdge: mPlan.SetColor mcPage, cSoft: mPlan.SetColor mcChosen, cChosen: mPlan.SetColor mcCaret, cNavy
    mPlan.SetColor mcWrong, cWrong: mPlan.SetColor mcBreak, IconTint(3): mPlan.SetColor mcBook, IconTint(2)
    mPlan.SetColor mcCalling, RGB(60, 160, 80): mPlan.SetColor mcRunning, RGB(224, 170, 0)
End Sub

' (see Overview.Follow)
Public Sub Follow(ByVal Total As Long, ByVal Top As Long, ByVal Page As Long, ByVal Caret As Long, ByVal Other As Long, ByVal RunLine As Long, ByVal CallLine As Long, ByRef WrongL() As Long, ByVal Wrongs As Long)
    Dim y1 As Long, y2 As Long
    mPlan.SetSize ScaleWidth, ScaleHeight, 15 / Screen.TwipsPerPixelX
    If mPlan.Follow(Total, Top, Page, Caret, Other, RunLine, CallLine, WrongL, Wrongs, y1, y2) Then Show1 y1, y2
End Sub

Private Sub Show1(ByVal Y1 As Long, ByVal Y2 As Long)
    PaintPicture [@LivePicture](mPlan.PixelsAt(Y2), ScaleWidth, Y2 - Y1 + 1), 0, Y1, ScaleWidth, Y2 - Y1 + 1
End Sub

Private Sub Stress(ByVal How As Long)
    Dim y1 As Long, y2 As Long
    If mPlan.Strong = How Then Exit Sub
    mPlan.Strong = How
    If mPlan.Again(y1, y2) Then Show1 y1, y2
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    RaiseEvent Pressed
    If Button <> 1 Then Exit Sub
    If Not mPlan.IsOnMark(Y) Then RaiseEvent Scrolled(mPlan.TopFor(Y))
    mPlan.Grab Y
    mPulls = True
    Stress 2
    Exit Sub
Fault:
    Oops "CodeMap.MouseDown"
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    If mPulls And (Button And 1) <> 0 Then
        RaiseEvent Scrolled(mPlan.Pulled(Y))
    Else
        mPulls = False
        Stress IIf(mPlan.IsOnMark(Y), 1, 0)
    End If
    Exit Sub
Fault:
    Oops "CodeMap.MouseMove"
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Fault
    mPulls = False
    Stress IIf(X >= 0 And X < ScaleWidth And mPlan.IsOnMark(Y), 1, 0)
    Exit Sub
Fault:
    Oops "CodeMap.MouseUp"
End Sub

Private Sub UserControl_MouseLeave()
    On Error GoTo Fault
    If Not mPulls Then Stress 0
    Exit Sub
Fault:
    Oops "CodeMap.MouseLeave"
End Sub

Private Sub UserControl_MouseCancel()
    On Error GoTo Fault
    mPulls = False
    Stress 0
    Exit Sub
Fault:
    Oops "CodeMap.MouseCancel"
End Sub

Private Sub UserControl_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
    On Error GoTo Fault
    RaiseEvent Rolled(Delta)
    Exit Sub
Fault:
    Oops "CodeMap.MouseWheel"
End Sub
