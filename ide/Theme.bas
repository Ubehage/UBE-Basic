Attribute VB_Name = "Theme"
' The colours of the IDE, light and dark, and sizes in points of the screen.
Option Explicit

Public IsDark As Boolean
Public cPaper As Long             ' behind text
Public cInk As Long
Public cSoft As Long              ' text of less weight
Public cEdge As Long              ' thin lines
Public cFace As Long              ' bars and margins
Public cNavy As Long              ' what is active
Public cChosen As Long            ' behind selected text and rows
Public cHeading As Long           ' the headings of the panes
Public cWord As Long              ' words of the language
Public cComment As Long
Public cStop As Long              ' a breakpoint's line
Public cStopInk As Long
Public cRunning As Long           ' the statement that runs next
Public cCalling As Long           ' a statement whose call is still running
Public cWrong As Long             ' underlines
Public cTip As Long
Public cTipInk As Long
Public cHover As Long
Public cThumb As Long             ' of a scroll bar

#If Linux Then
Public Const UI_FACE As String = "DejaVu Sans"
Public Const UI_POINTS As Single = 8.25
Public Const CODE_FACE As String = "DejaVu Sans Mono"
Public Const CODE_POINTS As Single = 9.75
#Else
Public Const UI_FACE As String = "Segoe UI"
Public Const UI_POINTS As Single = 9
Public Const CODE_FACE As String = "Consolas"
Public Const CODE_POINTS As Single = 10.5
#End If

Private mPart As Double

Public Sub PickTheme(ByVal Dark As Boolean)
    IsDark = Dark
    If Dark Then
        cPaper = RGB(30, 34, 39): cInk = RGB(223, 227, 234): cSoft = RGB(152, 162, 176): cEdge = RGB(62, 69, 80): cFace = RGB(42, 47, 55)
        cNavy = RGB(84, 134, 210): cChosen = RGB(49, 83, 127): cHeading = RGB(52, 59, 70): cWord = RGB(127, 178, 255): cComment = RGB(124, 196, 138)
        cStop = RGB(120, 40, 40): cStopInk = RGB(255, 255, 255): cRunning = RGB(98, 88, 22): cCalling = RGB(40, 80, 50): cWrong = RGB(255, 107, 96)
        cTip = RGB(58, 58, 44): cTipInk = RGB(232, 232, 214): cHover = RGB(58, 66, 78): cThumb = RGB(92, 102, 117)
    Else
        cPaper = RGB(255, 255, 255): cInk = RGB(29, 36, 48): cSoft = RGB(90, 100, 116): cEdge = RGB(201, 206, 214): cFace = RGB(238, 240, 243)
        cNavy = RGB(31, 58, 104): cChosen = RGB(207, 224, 247): cHeading = RGB(223, 227, 233): cWord = RGB(0, 0, 127): cComment = RGB(0, 122, 31)
        cStop = RGB(140, 29, 29): cStopInk = RGB(255, 255, 255): cRunning = RGB(255, 239, 122): cCalling = RGB(205, 236, 205): cWrong = RGB(192, 38, 28)
        cTip = RGB(255, 251, 224): cTipInk = RGB(29, 36, 48): cHover = RGB(217, 226, 238): cThumb = RGB(174, 182, 194)
    End If
End Sub

' The strokes of an icon on a field of 18 by 18: l line, b box, f filled box, c circle, d disc, t triangle to the right (x, y1, y2),
' # what follows in another colour (0 the text's, 1 green, 2 blue, 3 red, 4 yellow, 5 grey).
Public Function IconOf(ByVal Name As String) As String
    Select Case Name
    Case "new": IconOf = "l4,2,11,2 l11,2,14,5 l14,5,14,16 l14,16,4,16 l4,16,4,2 #1 l9,7,9,13 l6,10,12,10"
    Case "open": IconOf = "#4 f2,5,16,14 f2,3,8,5 #0 b2,5,16,14"
    Case "save": IconOf = "#2 b3,3,15,15 f6,3,12,7 b6,10,12,15"
    Case "cut": IconOf = "l5,3,11,12 l13,3,7,12 c5,14,2 c13,14,2"
    Case "copy": IconOf = "b3,3,11,12 b7,6,15,16"
    Case "paste": IconOf = "b3,4,13,15 f6,2,10,5 #2 b8,8,16,16"
    Case "undo": IconOf = "#2 l3,8,7,4 l3,8,7,12 l3,8,11,8 l11,8,14,11 l14,11,11,14 l11,14,8,14"
    Case "redo": IconOf = "#2 l15,8,11,4 l15,8,11,12 l15,8,7,8 l7,8,4,11 l4,11,7,14 l7,14,10,14"
    Case "find": IconOf = "c8,8,5 l11,11,16,16 l12,11,16,15"
    Case "run": IconOf = "#1 t5,3,15"
    Case "pause": IconOf = "#2 f5,4,8,14 f10,4,13,14"
    Case "stop": IconOf = "#3 f4,4,14,14"
    Case "into": IconOf = "l3,4,9,4 l3,8,7,8 #2 l10,7,10,14 l7,11,10,14 l13,11,10,14 #0 l13,16,17,16"
    Case "over": IconOf = "#2 l3,11,3,7 l3,7,6,4 l6,4,11,4 l11,4,14,7 l14,7,14,11 l11,8,14,11 l17,8,14,11 #0 l6,15,11,15"
    Case "out": IconOf = "#2 l9,14,9,5 l6,8,9,5 l12,8,9,5 #0 l3,16,15,16"
    Case "break": IconOf = "#3 d9,9,5"
    Case "split": IconOf = "b2,3,16,15 l9,3,9,15"
    Case "project": IconOf = "#2 b2,4,16,15 f2,4,16,7"
    Case "folder": IconOf = "#4 f2,5,16,14 f2,3,8,5"
    Case "form": IconOf = "#0 b2,3,16,15 #2 f2,3,16,6"
    Case "control": IconOf = "#0 b2,3,16,15 #1 f5,6,13,12"
    Case "module": IconOf = "#0 b4,2,14,16 #5 l6,6,12,6 l6,9,12,9 l6,12,12,12"
    Case "class": IconOf = "#4 f3,3,9,9 #2 f9,9,15,15"
    Case "page": IconOf = "#0 b3,4,15,16 #2 f3,2,9,4"
    Case "wrong": IconOf = "#3 d9,9,6 #6 l6,6,12,12 l12,6,6,12"
    Case "arrow": IconOf = "#4 t5,4,14"
    Case Else: IconOf = "#0 b4,2,14,16"
    End Select
End Function

Public Function IconTint(ByVal Which As Long) As Long
    Select Case Which
    Case 1: IconTint = IIf(IsDark, RGB(92, 190, 116), RGB(31, 122, 58))
    Case 2: IconTint = IIf(IsDark, RGB(110, 160, 230), RGB(44, 92, 160))
    Case 3: IconTint = IIf(IsDark, RGB(230, 90, 84), RGB(170, 36, 36))
    Case 4: IconTint = IIf(IsDark, RGB(224, 180, 70), RGB(222, 170, 50))
    Case 5: IconTint = cSoft
    Case 6: IconTint = vbWhite
    Case Else: IconTint = cInk
    End Select
End Function

' N points of a usual screen (96 in an inch) on this one.
Public Function Dp(ByVal N As Long) As Long
    If mPart = 0 Then mPart = 15 / Screen.TwipsPerPixelX
    Dp = CLng(N * mPart)
End Function
