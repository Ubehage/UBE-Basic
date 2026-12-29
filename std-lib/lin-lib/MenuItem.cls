VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MenuItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One item of a menu (MenuData.cls), with what Windows' MENUITEMINFO says of it, and its place in the bar or the popup window.
Option Explicit

Public Kind As Long               ' MFT_ ...
Public State As Long              ' MFS_ ...
Public Id As Long
Public Under As LongLong          ' the menu under it, 0 for none
Public Text As String
Public HasText As Boolean         ' it was given one, also an empty one
Public Data As LongLong
Public Picture As LongLong        ' HBMMENU_ ...: the icon and the buttons of a maximized MDI child, the signs of a window's own menu
Public X As Long
Public Y As Long
Public Wide As Long
Public High As Long
Public TextAt As Long             ' where its text stands, from its left side on
Public KeysAt As Long             ' where the shortcut keys stand, from the text on

Public Property Get IsLine() As Boolean
    IsLine = (Kind And &H800) <> 0
End Property

' A button of a maximized MDI child in the bar (HBMMENU_MBAR_RESTORE ...).
Public Property Get IsButton() As Boolean
    IsButton = Picture >= 2 And Picture <= 7
End Property

' One of the signs of a window's own menu (HBMMENU_POPUP_CLOSE ...).
Public Property Get HasSign() As Boolean
    HasSign = Picture >= 8 And Picture <= 11
End Property

Public Property Get IsGray() As Boolean
    IsGray = (State And 3) <> 0
End Property

' The text without its shortcut keys, and these.
Public Property Get Title() As String
    Dim k As Long
    k = InStr(Text, vbTab)
    If k = 0 Then Title = Text Else Title = Left$(Text, k - 1)
End Property

Public Property Get Keys() As String
    Dim k As Long
    k = InStr(Text, vbTab)
    If k > 0 Then Keys = Mid$(Text, k + 1)
End Property
