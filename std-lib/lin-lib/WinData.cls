VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WinData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A window (compiler/DESIGN.md "Forms on Linux"). Its places: X, Y are the outer corner, for a top window on the screen, for a child in the client
' area of its parent. In.. is how much of each side is not client area: border, scroll bars, menu bar, and for a top window the frame of the
' window manager.
Option Explicit

Public Handle As LongLong         ' X's window
Public Parent As LongLong         ' the window it is a part of, 0 for a top window
Public Owner As LongLong          ' a top window's owner
Public Proc As LongLong
Public Kind As WinKind            ' its class
Public Style As LongLong
Public ExStyle As LongLong
Public Id As LongLong
Public Text As String
Public X As Long
Public Y As Long
Public W As Long
Public H As Long
Public InLeft As Long
Public InTop As Long
Public InRight As Long
Public InBottom As Long
Public OutLeft As Long            ' the part of these that the window manager has
Public OutTop As Long
Public OutRight As Long
Public OutBottom As Long
Public Extra As LongLong          ' SetWindowLongPtr 0 and -21
Public User As LongLong
Public OwnDc As LongLong          ' CS_OWNDC
Public FirstKid As WinData        ' its children, the front one first
Public NextKid As WinData         ' its parent's next one behind it
Public Dirty As RectList          ' to be painted, in its client area; Nothing: nothing
Public DirtyBack As Boolean       ' and the background first
Public DirtyFrame As Boolean      ' the part outside the client area is to be painted
Public NewPlace As Boolean        ' its next SetWindowPos counts as a move (SetParent)
Public IsPlacing As Boolean          ' SetWindowPos activates it
Public NoDraw As Boolean          ' WM_SETREDRAW 0
Public Going As Boolean           ' it is being destroyed

Public Shape As RectList          ' SetWindowRgn: from its outer corner on; Nothing: all of it
Public HasGuest As Boolean        ' a window of another module is in it (Embeds)

' A top window:
Public IsTop As Boolean
Public Covered As RectList        ' where windows of other modules are in it, on the sheet; Nothing: there are none (Embeds)
Public Host As LongLong           ' the window of another module that it is in (Embeds), 0 for a real top window
Public Managed As Boolean         ' the window manager gives it a frame; else it is a popup (a menu, a list, a tip)
Public Sheet As LongLong          ' the picture of all that is in it, a bitmap
Public Bits As LongLong
Public SheetW As Long
Public SheetH As Long
Public Image As LongLong          ' X's XImage around the bits
Public Gc As LongLong
Public Dpy As LongLong            ' its thread's connection
Public Visual As LongLong
Public Input As LongLong          ' its input context (XIM)
Public IsMapped As Boolean
Public Todo As RectList           ' changed on the sheet, not yet on the screen
Public IsAlone As Boolean         ' it has a sheet of its own for a moment (PrintWindow)
Public AtX As Long               ' what X was told of its place and size
Public AtY As Long
Public AtW As Long
Public AtH As Long
Public AtMapped As Boolean
Public AskedAt As LongLong        ' when the window manager was asked for something (XEvents.CheckPlaces)
Public ToCheck As Boolean
Public IsPulled As Boolean        ' the user moves or sizes it with the mouse
Public PullTurns As Long          ' how many times the button was found up since
Public HasWish As Boolean         ' the program wants it here instead, once the button is up (WM_SIZING, WM_MOVING)
Public WishX As Long
Public WishY As Long
Public WishW As Long
Public WishH As Long
Public HasFrame As Boolean         ' Out.. are what the window manager said about this window
Public IsPlaced As Boolean        ' its place is the program's wish
Public NeedSize As Boolean        ' no WM_SIZE yet
Public Cloaked As Boolean         ' shown to the program, not to the user
Public BackX As Long              ' its place before it was minimized or maximized
Public BackY As Long
Public BackW As Long
Public BackH As Long
Public WasZoomed As Boolean       ' it was maximized before it was minimized
Public Focus As LongLong          ' the window in it that had the focus
Public Pointer As LongLong        ' the pointer it shows now
Public IconBig As LongLong
Public IconSmall As LongLong

Private mNames() As String        ' SetProp
Private mValues() As LongLong
Private mProps As Long

Public Property Get Prop(ByVal Name As String) As LongLong
    Dim i As Long
    For i = 0 To mProps - 1
        If mNames(i) = Name Then Prop = mValues(i): Exit Property
    Next
End Property

Public Property Let Prop(ByVal Name As String, ByVal Value As LongLong)
    Dim i As Long
    For i = 0 To mProps - 1
        If mNames(i) = Name Then mValues(i) = Value: Exit Property
    Next
    If mProps Mod 4 = 0 Then ReDim Preserve mNames(0 To mProps + 3): ReDim Preserve mValues(0 To mProps + 3)
    mNames(mProps) = Name: mValues(mProps) = Value
    mProps = mProps + 1
End Property

Public Sub DropProp(ByVal Name As String)
    Dim i As Long
    For i = 0 To mProps - 1
        If mNames(i) = Name Then
            mProps = mProps - 1
            mNames(i) = mNames(mProps): mValues(i) = mValues(mProps)
            Exit Sub
        End If
    Next
End Sub

Public Property Get IsShown() As Boolean
    IsShown = (Style And &H10000000) <> 0
End Property

Public Property Get ClientW() As Long
    ClientW = W - InLeft - InRight
    If ClientW < 0 Then ClientW = 0
End Property

Public Property Get ClientH() As Long
    ClientH = H - InTop - InBottom
    If ClientH < 0 Then ClientH = 0
End Property
