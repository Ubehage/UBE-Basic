Attribute VB_Name = "WinParts"
' Parts of windows that few programs have: a menu bar, and the captions of MDI children. They are reached through addresses that are 0 until
' a program makes its first menu or MDI client, so that programs without them do not carry them.
Option Explicit

Public BarProc As LongLong
Public CaptionProc As LongLong

Public Const BAR_HIGH As Long = 0         ' A: the width; gives the height
Public Const BAR_PAINT As Long = 1        ' A: the device context
Public Const BAR_MOUSE As Long = 2        ' A: a MSG with the place in the bar
Public Const BAR_KEY As Long = 3          ' A: a MSG
Public Const BAR_GET As Long = 4          ' the menu
Public Const BAR_KEYOFF As Long = 5       ' another key or a button went down: Alt is not alone any more
Public Const BAR_CANCEL As Long = 6       ' another program is used: an open menu closes
Public Const CAPTION_INSETS As Long = 0   ' A: styles (LongLongs) and 4 Longs for the result
Public Const CAPTION_PAINT As Long = 1
Public Const CAPTION_HIT As Long = 2      ' A, B: the place in the window
Public Const CAPTION_MOUSE As Long = 3    ' A: a MSG
Public Const CAPTION_COMMAND As Long = 4  ' A, B: of WM_SYSCOMMAND
Public Const CAPTION_MAKE As Long = 5     ' a new child: A: the parameters of CreateWindowExW as LongLongs

Public Sub BarStart()
    BarProc = AddressOf BarCall
End Sub

Private Function BarCall(ByVal hWnd As LongPtr, ByVal What As Long, ByVal A As LongPtr, ByVal B As LongPtr) As LongPtr
    Select Case What
    Case BAR_HIGH: BarCall = MenuBars.MenuBarHigh(hWnd, A)
    Case BAR_PAINT: MenuBars.MenuBarPaint hWnd, A
    Case BAR_MOUSE: BarCall = MenuBars.MenuBarMouse(hWnd, MemLong(A + 8), MemLong(A + 24), MemLong(A + 28))
    Case BAR_KEY: BarCall = MenuBars.MenuBarKey(hWnd, MemLong(A + 8), MemLongLong(A + 16), MemLongLong(A + 24))
    Case BAR_KEYOFF: MenuBars.MenuKeyOff
    Case BAR_CANCEL: MenuBars.MenuCancel
    Case BAR_GET: BarCall = MenuBars.GetMenu(hWnd)
    End Select
End Function

Public Sub CaptionStart()
    CaptionProc = AddressOf CaptionCall
End Sub

Private Function CaptionCall(ByVal hWnd As LongPtr, ByVal What As Long, ByVal A As LongPtr, ByVal B As LongPtr) As LongPtr
    Dim r(0 To 3) As Long, m(0 To 11) As LongLong
    Select Case What
    Case CAPTION_INSETS
        Captions.CaptionInsets hWnd, MemLongLong(A), MemLongLong(A + 8), r
        MemCopy A + 16, VarPtr(r(0)), 16
    Case CAPTION_PAINT: Captions.CaptionPaint hWnd, A
    Case CAPTION_HIT: CaptionCall = Captions.CaptionHit(hWnd, A, B)
    Case CAPTION_MOUSE: CaptionCall = Captions.CaptionMouse(hWnd, MemLong(A + 8), MemLongLong(A + 16), MemLongLong(A + 24))
    Case CAPTION_COMMAND: CaptionCall = Captions.CaptionCommand(hWnd, A, B)
    Case CAPTION_MAKE
        MemCopy VarPtr(m(0)), A, 96
        CaptionCall = MdiClient.MdiCreate(m(0), m(1), m(2), m(3), m(4), m(5), m(6), m(7), hWnd, m(10), m(11))
    End Select
End Function

' It has a menu bar.
Public Function HasBar(ByVal w As WinData) As Boolean
    If BarProc <> 0 And w.IsTop Then HasBar = CallProc(BarProc, w.Handle, BAR_GET, 0, 0) <> 0
End Function

' A message of the mouse or a key for the bar: A, B its parameters.
Public Function BarMessage(ByVal w As WinData, ByVal What As Long, ByVal Msg As Long, ByVal A As LongLong, ByVal B As LongLong) As Boolean
    Dim m(0 To 3) As LongLong
    m(0) = w.Handle: m(1) = Msg: m(2) = A: m(3) = B
    If BarProc <> 0 Then BarMessage = CallProc(BarProc, w.Handle, What, VarPtr(m(0)), 0) <> 0
End Function

' It is a part of another window and has a caption: an MDI child.
Public Function HasCaption(ByVal w As WinData) As Boolean
    HasCaption = Not w.IsTop And CaptionProc <> 0 And (w.Style And &HC00000) = &HC00000
End Function
