VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Dialogs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private mPanel As Panel

Public Function Ask() As String
    Dim p As New Panel
    p.Closer.Enabled = True
    p.Show vbModal
    Ask = p.Result
End Function

Public Sub ShowPanel(ByVal Caption As String)
    Set mPanel = New Panel
    mPanel.Caption = Caption
    mPanel.Show
End Sub

' A modal form that closes itself after a while.
Public Function AskFor(ByVal Caption As String, ByVal Milliseconds As Long) As String
    Dim p As New Panel
    p.Caption = Caption
    p.Closer.Interval = Milliseconds
    p.Closer.Enabled = True
    p.Show vbModal
    AskFor = p.Result
End Function

Public Function Say(ByVal Text As String) As Long
    Say = MsgBox(Text, vbInformation, "The component says")
End Function

Public Sub MovePanel(ByVal X As Long, ByVal Y As Long)
    mPanel.Move X * Screen.TwipsPerPixelX, Y * Screen.TwipsPerPixelY
End Sub

Public Property Get Ticks() As Long
    Ticks = mPanel.Ticks
End Property

Public Property Get Clicks() As Long
    Clicks = mPanel.Clicks
End Property

' The middle of the panel's button on the screen, in pixels.
Public Sub PressAt(X As Long, Y As Long)
    Dim edge As Single
    edge = (mPanel.Width - mPanel.ScaleWidth) / 2
    X = (mPanel.Left + edge + mPanel.Press.Left + mPanel.Press.Width / 2) / Screen.TwipsPerPixelX
    Y = (mPanel.Top + mPanel.Height - mPanel.ScaleHeight - edge + mPanel.Press.Top + mPanel.Press.Height / 2) / Screen.TwipsPerPixelY
End Sub

Public Property Get PanelText() As String
    PanelText = mPanel.Caption & "/" & mPanel.Answer.Text & "/" & Forms.Count
End Property

Public Sub ClosePanel()
    Unload mPanel
    Set mPanel = Nothing
End Sub
