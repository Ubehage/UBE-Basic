VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MdiKid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A child of an MDI client (MdiClient.bas).
Option Explicit

Public Window As LongLong
Public State As Long              ' as the client knows it: 0, 1 minimized, 2 maximized
Public WasSmall As Boolean        ' it was minimized before it was maximized
Public IsLit As Boolean           ' its caption is that of an active window
Public Menu As LongLong           ' its own menu, 0 until it is needed
Public Pressed As Long            ' the button of its caption that is held down: HTCLOSE ...
